//! Reads rich text cells of an XLSX file as HTML, as Laravel's `RichTextReader::toHtml` does.
//!
//! calamine returns only the plain text of a shared string, so the workbook parts are read here:
//! `xl/workbook.xml` and its relationships (sheet order and paths), `xl/sharedStrings.xml`, and the
//! sheet cells that point at a rich shared string or hold an inline rich string.

use crate::colour::Colours;
use crate::xlsx_io::XlsxIoError;
use quick_xml::escape::unescape;
use quick_xml::events::{BytesStart, Event};
use quick_xml::Reader;
use std::collections::HashMap;
use std::io::{Cursor, Read};

/// `(row, col)` (1-based) to the HTML of a rich text cell.
pub type RichMap = HashMap<(usize, usize), String>;

/// Font of one run as the file states it, with PhpSpreadsheet's defaults where the file is silent.
#[derive(Debug, Clone, PartialEq)]
struct RunFont {
    bold: bool,
    italic: bool,
    underline: bool,
    strike: bool,
    superscript: bool,
    subscript: bool,
    /// Six hex digits as the file writes them (`RRGGBB` from `AARRGGBB`).
    color: String,
    size: f64,
    name: String,
}

impl Default for RunFont {
    fn default() -> Self {
        RunFont {
            bold: false,
            italic: false,
            underline: false,
            strike: false,
            superscript: false,
            subscript: false,
            color: "000000".into(),
            size: 11.0,
            name: "Calibri".into(),
        }
    }
}

/// One piece of a rich string: a run with its font, or plain text outside any run.
enum Piece {
    Plain(String),
    Run(RunFont, String),
}

fn xml_err(e: impl std::fmt::Display) -> XlsxIoError {
    XlsxIoError::Read(format!("rich text: {e}"))
}

fn attr(e: &BytesStart, name: &str) -> Option<String> {
    e.attributes()
        .flatten()
        .find(|a| a.key.as_ref() == name)
        .map(|a| text_of(&a.value))
}

/// OOXML boolean attributes: absent means true, `0` and `false` mean false.
fn on_off(e: &BytesStart) -> bool {
    !matches!(attr(e, "val").as_deref(), Some("0") | Some("false"))
}

fn text_of(raw: &str) -> String {
    unescape(raw).map(|s| s.into_owned()).unwrap_or_else(|_| raw.to_string())
}

/// Reads the children of `rPr` up to its end, updating `font`.
fn read_run_properties(reader: &mut Reader<&[u8]>, font: &mut RunFont, colours: &Colours) -> Result<(), XlsxIoError> {
    loop {
        match reader.read_event().map_err(xml_err)? {
            Event::Start(e) | Event::Empty(e) => {
                match e.local_name().as_ref() {
                    "b" => font.bold = on_off(&e),
                    "i" => font.italic = on_off(&e),
                    // `<u/>` is a single underline; `val="none"` is no underline.
                    "u" => font.underline = attr(&e, "val").as_deref() != Some("none"),
                    "strike" => font.strike = on_off(&e),
                    "vertAlign" => match attr(&e, "val").as_deref() {
                        Some("superscript") => font.superscript = true,
                        Some("subscript") => font.subscript = true,
                        _ => {}
                    },
                    "sz" => {
                        if let Some(v) = attr(&e, "val").and_then(|v| v.trim().parse::<f64>().ok()) {
                            font.size = v;
                        }
                    }
                    "color" => {
                        font.color = colours.resolve(
                            attr(&e, "rgb").as_deref(),
                            attr(&e, "indexed").as_deref(),
                            attr(&e, "theme").as_deref(),
                            attr(&e, "tint").as_deref(),
                        );
                    }
                    "rFont" => {
                        if let Some(v) = attr(&e, "val") {
                            font.name = v;
                        }
                    }
                    _ => {}
                }
            }
            Event::End(e) if e.local_name().as_ref() == "rPr" => return Ok(()),
            Event::Eof => return Ok(()),
            _ => {}
        }
    }
}

/// Reads a `<r>` run up to its end.
fn read_run(reader: &mut Reader<&[u8]>, colours: &Colours) -> Result<Piece, XlsxIoError> {
    let mut font = RunFont::default();
    // PhpSpreadsheet reads a run without `rPr` as plain text, not as a formatted run.
    let mut has_properties = false;
    let mut text = String::new();
    let mut in_text = false;
    loop {
        match reader.read_event().map_err(xml_err)? {
            Event::Start(e) => match e.local_name().as_ref() {
                "rPr" => {
                    has_properties = true;
                    read_run_properties(reader, &mut font, colours)?
                }
                "t" => in_text = true,
                _ => {}
            },
            Event::Text(t) if in_text => text.push_str(&text_of(&t.xml10_content())),
            Event::GeneralRef(r) if in_text => text.push_str(&resolve_ref(&r)),
            Event::CData(c) if in_text => text.push_str(&c.xml10_content()),
            Event::End(e) => match e.local_name().as_ref() {
                "t" => in_text = false,
                "r" => return Ok(finish_run(has_properties, font, text)),
                _ => {}
            },
            Event::Eof => return Ok(finish_run(has_properties, font, text)),
            _ => {}
        }
    }
}

fn finish_run(has_properties: bool, font: RunFont, text: String) -> Piece {
    if has_properties {
        Piece::Run(font, text)
    } else {
        Piece::Plain(text)
    }
}

/// The text of an entity reference such as `&amp;` or `&#10;`.
fn resolve_ref(r: &quick_xml::events::BytesRef) -> String {
    let raw = format!("&{};", r.xml10_content());
    unescape(&raw).map(|s| s.into_owned()).unwrap_or(raw)
}

/// Reads a string item (`<si>` or `<is>`) up to `end`. Returns `Some(html)` only when the item has
/// at least one run: a plain string is read from the calamine value instead.
fn read_string_item(reader: &mut Reader<&[u8]>, end: &str, colours: &Colours) -> Result<Option<String>, XlsxIoError> {
    let mut pieces: Vec<Piece> = Vec::new();
    let mut plain = String::new();
    let mut in_plain_t = false;
    loop {
        match reader.read_event().map_err(xml_err)? {
            Event::Start(e) => match e.local_name().as_ref() {
                "r" => {
                    if !plain.is_empty() {
                        pieces.push(Piece::Plain(std::mem::take(&mut plain)));
                    }
                    pieces.push(read_run(reader, colours)?);
                }
                // Phonetic guides are not part of the text.
                "rPh" => skip_element(reader, "rPh")?,
                "t" => in_plain_t = true,
                _ => {}
            },
            Event::Text(t) if in_plain_t => plain.push_str(&text_of(&t.xml10_content())),
            Event::GeneralRef(r) if in_plain_t => plain.push_str(&resolve_ref(&r)),
            Event::CData(c) if in_plain_t => plain.push_str(&c.xml10_content()),
            Event::End(e) => match e.local_name().as_ref() {
                "t" => in_plain_t = false,
                n if n == end => break,
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }
    if !plain.is_empty() {
        pieces.push(Piece::Plain(plain));
    }
    if !pieces.iter().any(|p| matches!(p, Piece::Run(..))) {
        return Ok(None);
    }
    Ok(Some(pieces_to_html(&pieces)))
}

fn skip_element(reader: &mut Reader<&[u8]>, name: &str) -> Result<(), XlsxIoError> {
    let mut depth = 1;
    loop {
        match reader.read_event().map_err(xml_err)? {
            Event::Start(e) if e.local_name().as_ref() == name => depth += 1,
            Event::End(e) if e.local_name().as_ref() == name => {
                depth -= 1;
                if depth == 0 {
                    return Ok(());
                }
            }
            Event::Eof => return Ok(()),
            _ => {}
        }
    }
}

/// `htmlspecialchars` with the PHP 8 default flags (`ENT_QUOTES | ENT_HTML401`).
pub fn escape_text(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for c in s.chars() {
        match c {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&#039;"),
            other => out.push(other),
        }
    }
    out
}

/// `htmlspecialchars` with `ENT_COMPAT` (double quotes only), as used for the style attribute.
fn escape_attr(s: &str) -> String {
    s.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;")
}

/// PHP's `preg_replace('/[^\p{L}\p{N} _.,+\-]/u', '')` followed by `trim()`.
fn sanitize_font_name(name: &str) -> String {
    let kept: String = name
        .chars()
        .filter(|c| c.is_alphanumeric() || " _.,+-".contains(*c))
        .collect();
    kept.trim_matches(|c| matches!(c, ' ' | '\t' | '\n' | '\r' | '\0' | '\x0B')).to_string()
}

/// `RichTextReader::toCss`, in its order of declarations.
fn font_css(font: &RunFont) -> String {
    let mut css: Vec<String> = Vec::new();
    if font.bold {
        css.push("font-weight:bold".into());
    }
    match (font.underline, font.strike) {
        (true, true) => css.push("text-decoration:underline line-through".into()),
        (true, false) => css.push("text-decoration:underline".into()),
        (false, true) => css.push("text-decoration:line-through".into()),
        (false, false) => {}
    }
    if font.italic {
        css.push("font-style:italic".into());
    }
    css.push(format!("color:#{}", font.color));
    let name = sanitize_font_name(&font.name);
    if !name.is_empty() {
        css.push(format!("font-family:'{}'", name));
    }
    css.push(format!("font-size:{}pt", font.size));
    css.join("; ")
}

/// `RichTextReader::toHtml` over the pieces of one rich string.
fn pieces_to_html(pieces: &[Piece]) -> String {
    let mut html = String::new();
    for piece in pieces {
        match piece {
            Piece::Plain(text) => html.push_str(&escape_text(text)),
            Piece::Run(font, text) => {
                html.push_str(&format!("<span style=\"{}\">", escape_attr(&font_css(font))));
                let (open, close) = if font.superscript {
                    ("<sup>", "</sup>")
                } else if font.subscript {
                    ("<sub>", "</sub>")
                } else {
                    ("", "")
                };
                html.push_str(open);
                html.push_str(&escape_text(text));
                html.push_str(close);
                html.push_str("</span>");
            }
        }
    }
    html
}

/// Shared strings: `Some(html)` for each rich item, `None` for a plain one.
fn read_shared_strings(xml: &str, colours: &Colours) -> Result<Vec<Option<String>>, XlsxIoError> {
    let mut reader = Reader::from_str(xml);
    let mut out = Vec::new();
    loop {
        match reader.read_event().map_err(xml_err)? {
            Event::Start(e) if e.local_name().as_ref() == "si" => {
                out.push(read_string_item(&mut reader, "si", colours)?);
            }
            // An empty `<si/>` is still a shared string, so it takes an index.
            Event::Empty(e) if e.local_name().as_ref() == "si" => out.push(None),
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(out)
}

/// Entries of the XLSX zip, by path, as text.
fn read_entry(zip: &mut zip::ZipArchive<Cursor<Vec<u8>>>, name: &str) -> Result<Option<String>, XlsxIoError> {
    let Ok(mut file) = zip.by_name(name) else {
        return Ok(None);
    };
    let mut text = String::new();
    file.read_to_string(&mut text).map_err(|e| XlsxIoError::Read(e.to_string()))?;
    Ok(Some(text))
}

/// Sheet part paths in workbook order, from `xl/workbook.xml` and its relationships.
fn sheet_paths(zip: &mut zip::ZipArchive<Cursor<Vec<u8>>>) -> Result<Vec<String>, XlsxIoError> {
    let Some(workbook) = read_entry(zip, "xl/workbook.xml")? else {
        return Ok(Vec::new());
    };
    let rels = read_entry(zip, "xl/_rels/workbook.xml.rels")?.unwrap_or_default();

    let mut targets: HashMap<String, String> = HashMap::new();
    let mut reader = Reader::from_str(&rels);
    loop {
        match reader.read_event().map_err(xml_err)? {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "Relationship" => {
                if let (Some(id), Some(target)) = (attr(&e, "Id"), attr(&e, "Target")) {
                    targets.insert(id, target);
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }

    let mut paths = Vec::new();
    let mut reader = Reader::from_str(&workbook);
    loop {
        match reader.read_event().map_err(xml_err)? {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "sheet" => {
                let target = attr(&e, "r:id").and_then(|id| targets.get(&id).cloned()).unwrap_or_default();
                let path = match target.strip_prefix('/') {
                    Some(absolute) => absolute.to_string(),
                    None => format!("xl/{}", target),
                };
                paths.push(path);
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(paths)
}

/// Rich text cells of one sheet part, as HTML.
fn read_sheet_rich(xml: &str, shared: &SharedStrings, colours: &Colours) -> Result<RichMap, XlsxIoError> {
    let mut out = RichMap::new();
    let mut reader = Reader::from_str(xml);
    loop {
        match reader.read_event().map_err(xml_err)? {
            Event::Start(e) if e.local_name().as_ref() == "c" => {
                let Some(cell) = attr(&e, "r").and_then(|r| parse_ref(&r)) else {
                    continue;
                };
                match attr(&e, "t").as_deref() {
                    Some("s") => {
                        let value = read_cell_value(&mut reader)?;
                        let index = value.trim().parse::<usize>().ok();
                        // A broken shared string table only fails the sheets that refer to it.
                        let items = shared.as_ref().map_err(|e| XlsxIoError::Read(format!("{e:?}")))?;
                        if let Some(Some(html)) = index.and_then(|i| items.get(i)) {
                            out.insert(cell, html.clone());
                        }
                    }
                    Some("inlineStr") => {
                        if let Some(html) = read_inline_string(&mut reader, colours)? {
                            out.insert(cell, html);
                        }
                    }
                    _ => {}
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(out)
}

/// The text of a cell's `<v>` up to the cell's end.
fn read_cell_value(reader: &mut Reader<&[u8]>) -> Result<String, XlsxIoError> {
    let mut value = String::new();
    let mut in_v = false;
    loop {
        match reader.read_event().map_err(xml_err)? {
            Event::Start(e) if e.local_name().as_ref() == "v" => in_v = true,
            Event::Text(t) if in_v => value.push_str(&t.xml10_content()),
            Event::End(e) if e.local_name().as_ref() == "v" => in_v = false,
            Event::End(e) if e.local_name().as_ref() == "c" => return Ok(value),
            Event::Eof => return Ok(value),
            _ => {}
        }
    }
}

/// The `<is>` of an inline string cell, up to the cell's end.
fn read_inline_string(reader: &mut Reader<&[u8]>, colours: &Colours) -> Result<Option<String>, XlsxIoError> {
    loop {
        match reader.read_event().map_err(xml_err)? {
            Event::Start(e) if e.local_name().as_ref() == "is" => {
                let html = read_string_item(reader, "is", colours)?;
                skip_to_cell_end(reader)?;
                return Ok(html);
            }
            Event::End(e) if e.local_name().as_ref() == "c" => return Ok(None),
            Event::Eof => return Ok(None),
            _ => {}
        }
    }
}

fn skip_to_cell_end(reader: &mut Reader<&[u8]>) -> Result<(), XlsxIoError> {
    loop {
        match reader.read_event().map_err(xml_err)? {
            Event::End(e) if e.local_name().as_ref() == "c" => return Ok(()),
            Event::Eof => return Ok(()),
            _ => {}
        }
    }
}

/// `B12` to `(12, 2)`.
fn parse_ref(r: &str) -> Option<(usize, usize)> {
    let letters: String = r.chars().take_while(|c| c.is_ascii_alphabetic()).collect();
    let digits = &r[letters.len()..];
    if letters.is_empty() || digits.is_empty() {
        return None;
    }
    // Columns beyond XFD (16384) are not valid cells: reject them rather than overflow.
    let mut col = 0usize;
    for b in letters.to_ascii_uppercase().bytes() {
        col = col.checked_mul(26)?.checked_add((b - b'A' + 1) as usize)?;
        if col > 16_384 {
            return None;
        }
    }
    let row: usize = digits.parse().ok()?;
    Some((row, col))
}

/// The theme part's path, from the workbook relationships (PhpSpreadsheet reads the theme only through them).
fn theme_path(rels: &str) -> Option<String> {
    let mut reader = Reader::from_str(rels);
    loop {
        match reader.read_event().ok()? {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "Relationship" => {
                let is_theme = attr(&e, "Type").is_some_and(|t| t.ends_with("/theme"));
                if let (true, Some(target)) = (is_theme, attr(&e, "Target")) {
                    return Some(match target.strip_prefix('/') {
                        Some(absolute) => absolute.to_string(),
                        None => format!("xl/{}", target),
                    });
                }
            }
            Event::Eof => return None,
            _ => {}
        }
    }
}

/// The shared string table: an error here fails only the sheets that refer to it.
type SharedStrings = Result<Vec<Option<String>>, XlsxIoError>;

/// The rich text cells of every sheet, in workbook order. Sheets without rich text have an empty map.
/// A sheet whose XML cannot be read is an `Err` for that sheet only.
pub fn read_xlsx_rich_html(bytes: &[u8]) -> Result<Vec<Result<RichMap, XlsxIoError>>, XlsxIoError> {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes.to_vec())).map_err(|e| XlsxIoError::Read(e.to_string()))?;
    let rels = read_entry(&mut zip, "xl/_rels/workbook.xml.rels")?.unwrap_or_default();
    let theme_xml = match theme_path(&rels) {
        Some(path) => read_entry(&mut zip, &path)?,
        None => None,
    };
    let styles_xml = read_entry(&mut zip, "xl/styles.xml")?;
    let colours = Colours::from_parts(theme_xml.as_deref(), styles_xml.as_deref());
    let shared: SharedStrings = match read_entry(&mut zip, "xl/sharedStrings.xml")? {
        Some(xml) => read_shared_strings(&xml, &colours),
        None => Ok(Vec::new()),
    };
    let mut sheets = Vec::new();
    for path in sheet_paths(&mut zip)? {
        let map = match read_entry(&mut zip, &path)? {
            Some(xml) => read_sheet_rich(&xml, &shared, &colours),
            None => Ok(RichMap::new()),
        };
        sheets.push(map);
    }
    Ok(sheets)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::rich_text::html_to_runs;
    use crate::xlsx_io::{write_sheet_specs, CellRich, SheetSpec};
    use crate::value::Value;
    use std::io::Cursor;

    /// `RichTextReader::toHtml` of PhpSpreadsheet 5.13 (PHP 8.3) for rows 1..31 of
    /// `tests/fixtures/php_rich_export.xlsx`, written by PhpSpreadsheet from the HTML cases of
    /// `rich_text.rs`. An empty string is an empty cell.
    const PHP_READER_OF_PHP_FILE: &[&str] = &[
    "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">plain text</span>",
    "<span style=\"font-weight:bold; color:#000000; font-family:'Calibri'; font-size:11pt\">bold</span><span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\"> rest</span>",
    "<span style=\"font-weight:bold; color:#000000; font-family:'Calibri'; font-size:11pt\">st</span>",
    "<span style=\"font-style:italic; color:#000000; font-family:'Calibri'; font-size:11pt\">it</span>",
    "<span style=\"font-style:italic; color:#000000; font-family:'Calibri'; font-size:11pt\">em</span>",
    "<span style=\"text-decoration:underline; color:#000000; font-family:'Calibri'; font-size:11pt\">under</span>",
    "<span style=\"text-decoration:underline; color:#000000; font-family:'Calibri'; font-size:11pt\">ins</span>",
    "<span style=\"text-decoration:line-through; color:#000000; font-family:'Calibri'; font-size:11pt\">strike</span>",
    "<span style=\"text-decoration:line-through; color:#000000; font-family:'Calibri'; font-size:11pt\">del</span>",
    "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">x</span><span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\"><sup>2</sup></span>",
    "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">H</span><span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\"><sub>2</sub></span><span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">O</span>",
    "<span style=\"color:#FF0000; font-family:'Calibri'; font-size:11pt\">red</span>",
    "<span style=\"color:#ff0000; font-family:'Calibri'; font-size:11pt\">named</span>",
    "<span style=\"color:#0080ff; font-family:'Calibri'; font-size:11pt\">rgb</span>",
    "<span style=\"color:#000000; font-family:'Calibri'; font-size:5pt\">big</span>",
    "<span style=\"color:#000000; font-family:'Arial'; font-size:11pt\">face</span>",
    "<span style=\"font-weight:bold; font-style:italic; color:#000000; font-family:'Calibri'; font-size:11pt\">both</span>",
    "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">a</span><span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">\nb</span>",
    "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">para</span>",
    "<span style=\"font-weight:bold; color:#000000; font-family:'Calibri'; font-size:11pt\">a </span><span style=\"font-weight:bold; font-style:italic; color:#000000; font-family:'Calibri'; font-size:11pt\">b</span><span style=\"font-weight:bold; color:#000000; font-family:'Calibri'; font-size:11pt\"> c</span>",
    "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">&amp; &lt;tag&gt;</span>",
    "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">lead and trail </span>",
    "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">sp</span><span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\"> after</span>",
    "",
    "",
    "<span style=\"font-weight:bold; color:#000000; font-family:'Calibri'; font-size:11pt\">x</span><span style=\"font-weight:bold; color:#000000; font-family:'Calibri'; font-size:11pt\">y</span>",
    "<span style=\"font-weight:bold; color:#00ff00; font-family:'Calibri'; font-size:11pt\">g</span><span style=\"color:#00ff00; font-family:'Calibri'; font-size:11pt\"> n</span>",
    "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">line1 line2</span>",
    "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">head</span>",
    "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">item</span>",
    "",
    ];

    #[test]
    fn php_written_rich_cells_read_like_phpspreadsheet() {
        let bytes = include_bytes!("../tests/fixtures/php_rich_export.xlsx");
        let sheets = read_xlsx_rich_html(bytes).unwrap();
        for (i, want) in PHP_READER_OF_PHP_FILE.iter().enumerate() {
            let row = i + 1;
            let got = sheets[0].as_ref().unwrap().get(&(row, 1)).cloned().unwrap_or_default();
            assert_eq!(got, *want, "row {row}");
        }
    }

    /// Expected HTML for the cells of the Rust-written file that PhpSpreadsheet reads as rich text.
    const PHP_READER_OF_RUST_FILE: &[(usize, &str)] = &[
        (2, "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">plain text</span>"),
        (3, "<span style=\"font-weight:bold; color:#000000; font-family:'Calibri'; font-size:11pt\">bold</span><span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\"> rest</span>"),
        (4, "<span style=\"font-weight:bold; color:#000000; font-family:'Calibri'; font-size:11pt\">st</span>"),
        (5, "<span style=\"font-style:italic; color:#000000; font-family:'Calibri'; font-size:11pt\">it</span>"),
        (6, "<span style=\"font-style:italic; color:#000000; font-family:'Calibri'; font-size:11pt\">em</span>"),
        (7, "<span style=\"text-decoration:underline; color:#000000; font-family:'Calibri'; font-size:11pt\">under</span>"),
        (8, "<span style=\"text-decoration:underline; color:#000000; font-family:'Calibri'; font-size:11pt\">ins</span>"),
        (9, "<span style=\"text-decoration:line-through; color:#000000; font-family:'Calibri'; font-size:11pt\">strike</span>"),
        (10, "<span style=\"text-decoration:line-through; color:#000000; font-family:'Calibri'; font-size:11pt\">del</span>"),
        (11, "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">x</span><span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\"><sup>2</sup></span>"),
        (12, "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">H</span><span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\"><sub>2</sub></span><span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">O</span>"),
        (13, "<span style=\"color:#FF0000; font-family:'Calibri'; font-size:11pt\">red</span>"),
        (14, "<span style=\"color:#FF0000; font-family:'Calibri'; font-size:11pt\">named</span>"),
        (15, "<span style=\"color:#0080FF; font-family:'Calibri'; font-size:11pt\">rgb</span>"),
        (16, "<span style=\"color:#000000; font-family:'Calibri'; font-size:5pt\">big</span>"),
        (17, "<span style=\"color:#000000; font-family:'Arial'; font-size:11pt\">face</span>"),
        (18, "<span style=\"font-weight:bold; font-style:italic; color:#000000; font-family:'Calibri'; font-size:11pt\">both</span>"),
        (19, "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">a</span><span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">\nb</span>"),
        (20, "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">para</span>"),
        (21, "<span style=\"font-weight:bold; color:#000000; font-family:'Calibri'; font-size:11pt\">a </span><span style=\"font-weight:bold; font-style:italic; color:#000000; font-family:'Calibri'; font-size:11pt\">b</span><span style=\"font-weight:bold; color:#000000; font-family:'Calibri'; font-size:11pt\"> c</span>"),
        (22, "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">&amp; &lt;tag&gt;</span>"),
        (23, "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">lead and trail </span>"),
        (24, "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">sp</span><span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\"> after</span>"),
        (27, "<span style=\"font-weight:bold; color:#000000; font-family:'Calibri'; font-size:11pt\">x</span><span style=\"font-weight:bold; color:#000000; font-family:'Calibri'; font-size:11pt\">y</span>"),
        (28, "<span style=\"font-weight:bold; color:#00FF00; font-family:'Calibri'; font-size:11pt\">g</span><span style=\"color:#00FF00; font-family:'Calibri'; font-size:11pt\"> n</span>"),
        (29, "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">line1 line2</span>"),
        (30, "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">head</span>"),
        (31, "<span style=\"color:#000000; font-family:'Calibri'; font-size:11pt\">item</span>"),
    ];

    #[test]
    fn rust_written_rich_cells_read_like_phpspreadsheet() {
        let cases: Vec<&str> = vec!["plain text", "<b>bold</b> rest", "<strong>st</strong>", "<i>it</i>", "<em>em</em>", "<u>under</u>", "<ins>ins</ins>", "<s>strike</s>", "<del>del</del>", "x<sup>2</sup>", "H<sub>2</sub>O", "<font color=\"#FF0000\">red</font>", "<font color=\"red\">named</font>", "<font color=\"rgb(0, 128, 255)\">rgb</font>", "<font size=\"5\">big</font>", "<font face=\"Arial\">face</font>", "<b><i>both</i></b>", "a<br>b", "<p>para</p>", "<b>a <i>b</i> c</b>", "&amp; &lt;tag&gt;", "  lead and trail  ", "<span>sp</span> after", "<b></b>", "", "<b>x</b><b>y</b>", "<font color=\"#00ff00\"><b>g</b> n</font>", "line1\nline2", "<h1>head</h1>", "<ul><li>item</li></ul>"];
        let mut grid = vec![vec![Value::Str("Rich".into())]];
        let mut rich = Vec::new();
        for (k, html) in cases.iter().enumerate() {
            let runs = html_to_runs(html);
            grid.push(vec![Value::Str(crate::rich_text::plain_text(&runs))]);
            rich.push(CellRich { row: k + 2, col: 1, runs });
        }
        let spec = SheetSpec { title: "Sheet1".into(), grid, rich, ..Default::default() };
        let bytes = write_sheet_specs(&[spec]).unwrap();
        let sheets = read_xlsx_rich_html(&bytes).unwrap();
        // Colour hex case is compared without case: PhpSpreadsheet keeps the case of the source
        // colour (`#00ff00`, `red` as `ff0000`), but a Rust colour is a number. Documented in PORTING-RUST.md.
        for (row, want) in PHP_READER_OF_RUST_FILE {
            let got = sheets[0].as_ref().unwrap().get(&(*row, 1)).cloned().unwrap_or_default();
            assert_eq!(got.to_ascii_lowercase(), want.to_ascii_lowercase(), "row {row}");
        }
        // Cells without rich text are absent from the map (the caller escapes the plain value).
        for row in 1..=31usize {
            if !PHP_READER_OF_RUST_FILE.iter().any(|(r, _)| *r == row) {
                assert!(!sheets[0].as_ref().unwrap().contains_key(&(row, 1)), "row {row} should be plain");
            }
        }
    }

    #[test]
    fn empty_shared_string_takes_an_index_and_cdata_is_text() {
        let xml = r#"<sst><si/><si><r><rPr><b/></rPr><t><![CDATA[Hi <there>]]></t></r></si></sst>"#;
        let items = read_shared_strings(xml, &Colours::default()).unwrap();
        assert_eq!(items.len(), 2);
        assert_eq!(items[0], None);
        let html = items[1].clone().expect("rich");
        assert!(html.contains(">Hi &lt;there&gt;</span>"), "{html}");
    }

    #[test]
    fn cell_references_beyond_xfd_are_rejected() {
        assert_eq!(parse_ref("XFD1"), Some((1, 16_384)));
        assert_eq!(parse_ref("XFE1"), None);
        assert_eq!(parse_ref("AAAAAAAAAAAAAAAAAAAAAAAAAAA1"), None);
    }

    #[test]
    fn rich_cell_keeps_its_column_style() {
        // A rich cell in a column with a number format keeps that format (PhpSpreadsheet keeps the cell style).
        let spec = SheetSpec {
            title: "Sheet1".into(),
            grid: vec![vec![Value::Str("Rich".into())], vec![Value::Str("x".into())]],
            column_formats: vec![(1, "0.00".into())],
            rich: vec![CellRich { row: 2, col: 1, runs: html_to_runs("<b>x</b>") }],
            ..Default::default()
        };
        let bytes = write_sheet_specs(&[spec]).unwrap();
        let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
        let mut xml = String::new();
        zip.by_name("xl/worksheets/sheet1.xml").unwrap().read_to_string(&mut xml).unwrap();
        let cell = xml.split("<c ").find(|c| c.starts_with("r=\"A2\"")).expect("A2 written");
        assert!(cell.contains(" s=\""), "rich cell has no style index: {cell}");
    }

    #[test]
    fn escape_matches_htmlspecialchars_defaults() {
        assert_eq!(escape_text("a & <b> \"q\" 'x'"), "a &amp; &lt;b&gt; &quot;q&quot; &#039;x&#039;");
    }

    #[test]
    fn font_css_defaults_and_order() {
        let font = RunFont { bold: true, italic: true, underline: true, strike: true, ..Default::default() };
        assert_eq!(
            font_css(&font),
            "font-weight:bold; text-decoration:underline line-through; font-style:italic; color:#000000; font-family:'Calibri'; font-size:11pt"
        );
        assert_eq!(sanitize_font_name("Ari\"al;x"), "Arialx");
    }
}
