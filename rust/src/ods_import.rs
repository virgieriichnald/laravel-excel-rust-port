//! ODS import (`Excel::import` with an `.ods` file): the values of PhpSpreadsheet's ODS reader as
//! Laravel-Excel's `toArray` gets them. Verified against PhpSpreadsheet through Laravel's own import
//! (see `PORTING-RUST.md`, section 39).
//!
//! Value rules, from the probe through Laravel:
//! - a boolean is a `Bool`; a number (float, percentage, currency) is an `Int` when it is whole, else
//!   a `Float`; a date is its Excel serial number, and a time is its fraction of a day;
//! - text is the text of its paragraphs, joined with `\n`; `text:s` is spaces, `text:line-break`
//!   is `\n`, and `text:tab` adds nothing;
//! - a formula is the text `=...` of the formula, read back to Excel syntax (see `formula_from_ods`),
//!   and not its cached value;
//! - an empty cell is `Null`. Rows and columns are padded to the widest row, and trailing empty
//!   rows and cells are dropped.

use std::io::Cursor;

use quick_xml::escape::unescape;
use quick_xml::events::{BytesStart, Event};
use quick_xml::Reader;

use crate::value::{number_value, Value};
use crate::xlsx_io::Sheets;

#[derive(Debug)]
pub struct OdsReadError(pub String);

impl std::fmt::Display for OdsReadError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "ods: {}", self.0)
    }
}

fn err(e: impl std::fmt::Display) -> OdsReadError {
    OdsReadError(e.to_string())
}

/// The sheets of an ODS document (title, grid of values), in workbook order.
pub fn read_ods_sheets(bytes: &[u8]) -> Result<Sheets, OdsReadError> {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes.to_vec())).map_err(err)?;
    let mut entry = zip.by_name("content.xml").map_err(err)?;
    let mut xml = String::new();
    std::io::Read::read_to_string(&mut entry, &mut xml).map_err(err)?;
    read_content(&xml)
}

fn attr(e: &BytesStart, name: &str) -> Option<String> {
    e.attributes()
        .flatten()
        .find(|a| a.key.as_ref() == name)
        .map(|a| text_of(&a.value))
}

fn repeat(e: &BytesStart, name: &str) -> usize {
    attr(e, name).and_then(|v| v.parse::<usize>().ok()).filter(|n| *n >= 1).unwrap_or(1)
}

/// One `table:table-cell` (or covered cell) while it is being read.
#[derive(Default)]
struct RawCell {
    value_type: Option<String>,
    value: Option<String>,
    boolean: Option<String>,
    date: Option<String>,
    time: Option<String>,
    formula: Option<String>,
    text: String,
    paragraphs: usize,
}

/// Reads the `content.xml` of an ODS package.
pub fn read_content(xml: &str) -> Result<Sheets, OdsReadError> {
    let mut reader = Reader::from_str(xml);
    let mut sheets: Sheets = Vec::new();
    let mut table: Option<(String, Vec<Vec<Value>>)> = None;
    let mut row: Option<Vec<Value>> = None;
    // Empty cells seen since the last value: they are written only once a value follows them in the row.
    let mut pending_nulls = 0usize;
    let mut row_repeat = 1usize;
    let mut cell: Option<RawCell> = None;
    let mut cell_repeat = 1usize;
    loop {
        let event = reader.read_event().map_err(err)?;
        let self_closing = matches!(event, Event::Empty(_));
        match event {
            Event::Eof => break,
            Event::Start(e) | Event::Empty(e) => match e.name().as_ref() {
                "table:table" => {
                    let title = attr(&e, "table:name").unwrap_or_default();
                    if self_closing {
                        // An empty sheet has no end tag: it is still a sheet.
                        sheets.push((title, Vec::new()));
                    } else {
                        table = Some((title, Vec::new()));
                    }
                }
                "table:table-row" => {
                    row = Some(Vec::new());
                    pending_nulls = 0;
                    row_repeat = repeat(&e, "table:number-rows-repeated");
                    if self_closing {
                        // An empty row has no cells and no end tag.
                        if let (Some(r), Some((_, grid))) = (row.take(), table.as_mut()) {
                            push_rows(grid, &r, row_repeat);
                        }
                        row_repeat = 1;
                    }
                }
                "table:table-cell" | "table:covered-table-cell" => {
                    cell_repeat = repeat(&e, "table:number-columns-repeated");
                    cell = Some(RawCell {
                        value_type: attr(&e, "office:value-type"),
                        value: attr(&e, "office:value"),
                        boolean: attr(&e, "office:boolean-value"),
                        date: attr(&e, "office:date-value"),
                        time: attr(&e, "office:time-value"),
                        formula: attr(&e, "table:formula"),
                        ..RawCell::default()
                    });
                    if self_closing {
                        push_cell(&mut row, &mut pending_nulls, cell.take(), cell_repeat);
                    }
                }
                "text:p" => {
                    if let Some(c) = cell.as_mut() {
                        if c.paragraphs > 0 {
                            c.text.push('\n');
                        }
                        c.paragraphs += 1;
                    }
                }
                "text:s" => {
                    if let Some(c) = cell.as_mut() {
                        let n = attr(&e, "text:c").and_then(|v| v.parse::<usize>().ok()).unwrap_or(1);
                        c.text.extend(std::iter::repeat_n(' ', n));
                    }
                }
                "text:line-break" => {
                    if let Some(c) = cell.as_mut() {
                        c.text.push('\n');
                    }
                }
                _ => {}
            },
            Event::Text(t) => {
                if let Some(c) = cell.as_mut() {
                    c.text.push_str(&text_of(&t.xml10_content()));
                }
            }
            Event::GeneralRef(r) => {
                if let Some(c) = cell.as_mut() {
                    c.text.push_str(&resolve_ref(&r));
                }
            }
            Event::CData(d) => {
                if let Some(c) = cell.as_mut() {
                    c.text.push_str(&d.xml10_content());
                }
            }
            Event::End(e) => match e.name().as_ref() {
                "table:table-cell" | "table:covered-table-cell" => {
                    push_cell(&mut row, &mut pending_nulls, cell.take(), cell_repeat);
                }
                "table:table-row" => {
                    if let Some(r) = row.take() {
                        if let Some((_, grid)) = table.as_mut() {
                            push_rows(grid, &r, row_repeat);
                        }
                    }
                    row_repeat = 1;
                }
                "table:table" => {
                    if let Some(t) = table.take() {
                        sheets.push(t);
                    }
                }
                _ => {}
            },
            _ => {}
        }
    }
    Ok(sheets.into_iter().map(|(name, grid)| (name, finish_grid(grid))).collect())
}

/// The text of a raw XML text node, with its entities resolved.
fn text_of(raw: &str) -> String {
    unescape(raw).map(|s| s.into_owned()).unwrap_or_else(|_| raw.to_string())
}

/// The text of an entity reference such as `&amp;` or `&#10;`.
fn resolve_ref(r: &quick_xml::events::BytesRef) -> String {
    let raw = format!("&{};", r.xml10_content());
    unescape(&raw).map(|s| s.into_owned()).unwrap_or(raw)
}

/// Largest sheet the reader keeps: the Excel grid. Repeats past it are ignored, not materialised.
const MAX_ROWS: usize = 1_048_576;

/// Appends `repeat` copies of a finished row, up to the Excel row limit.
fn push_rows(grid: &mut Vec<Vec<Value>>, row: &[Value], repeat: usize) {
    let room = MAX_ROWS.saturating_sub(grid.len());
    for _ in 0..repeat.min(room) {
        grid.push(row.to_vec());
    }
}

/// Appends a cell `repeat` times. An empty cell is only counted in `pending_nulls`: it is written when a
/// value follows it in the row, so a long run of empty cells at the end of a row is never allocated.
fn push_cell(row: &mut Option<Vec<Value>>, pending_nulls: &mut usize, cell: Option<RawCell>, repeat: usize) {
    let Some(row) = row.as_mut() else { return };
    let value = match cell {
        Some(c) => cell_value(&c),
        None => Value::Null,
    };
    let room = crate::column_ref::MAX_COLUMN.saturating_sub(row.len() + *pending_nulls);
    if matches!(value, Value::Null) {
        *pending_nulls = pending_nulls.saturating_add(repeat.min(room));
        return;
    }
    row.extend(std::iter::repeat_n(Value::Null, (*pending_nulls).min(crate::column_ref::MAX_COLUMN)));
    *pending_nulls = 0;
    let room = crate::column_ref::MAX_COLUMN.saturating_sub(row.len());
    row.extend(std::iter::repeat_n(value, repeat.min(room)));
}

/// The value of a finished cell, as described in the module comment.
fn cell_value(c: &RawCell) -> Value {
    if let Some(formula) = &c.formula {
        return Value::Str(formula_from_ods(formula));
    }
    let text = c.text.clone();
    match c.value_type.as_deref() {
        Some("float") | Some("percentage") | Some("currency") => match c.value.as_deref().and_then(|v| v.parse::<f64>().ok()) {
            Some(n) => number_value(n),
            None => text_value(text),
        },
        Some("boolean") => match c.boolean.as_deref() {
            Some(b) => Value::Bool(b == "true"),
            None => text_value(text),
        },
        Some("date") => match c.date.as_deref().and_then(date_serial) {
            Some(n) => number_value(n),
            None => text_value(text),
        },
        Some("time") => match c.time.as_deref().and_then(duration_fraction) {
            Some(n) => number_value(n),
            None => text_value(text),
        },
        _ => text_value(text),
    }
}

fn text_value(text: String) -> Value {
    if text.is_empty() {
        Value::Null
    } else {
        Value::Str(text)
    }
}

/// Days since 1970-01-01 of a proleptic Gregorian date (Howard Hinnant's algorithm).
fn days_from_civil(y: i64, m: i64, d: i64) -> i64 {
    let y = if m <= 2 { y - 1 } else { y };
    let era = if y >= 0 { y } else { y - 399 } / 400;
    let yoe = y - era * 400;
    let mp = (m + 9) % 12;
    let doy = (153 * mp + 2) / 5 + d - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era * 146_097 + doe - 719_468
}

/// The Excel serial of an ODS `date-value` (`2023-01-15` or `2023-01-15T10:30:00`).
fn date_serial(value: &str) -> Option<f64> {
    let (date, time) = match value.split_once('T') {
        Some((d, t)) => (d, Some(t)),
        None => (value, None),
    };
    let mut parts = date.splitn(3, '-');
    let y: i64 = parts.next()?.parse().ok()?;
    let m: i64 = parts.next()?.parse().ok()?;
    let d: i64 = parts.next()?.parse().ok()?;
    let days = days_from_civil(y, m, d) - days_from_civil(1899, 12, 30);
    let fraction = match time {
        Some(t) => {
            let mut hms = t.split(':');
            let h: f64 = hms.next()?.parse().ok()?;
            let mi: f64 = hms.next()?.parse().ok()?;
            let s: f64 = hms.next().unwrap_or("0").parse().ok()?;
            (h * 3600.0 + mi * 60.0 + s) / 86_400.0
        }
        None => 0.0,
    };
    Some(days as f64 + fraction)
}

/// The fraction of a day of an ODS `time-value` (`PT12H00M00S`, `P1DT2H`).
fn duration_fraction(value: &str) -> Option<f64> {
    let rest = value.strip_prefix('P')?;
    let (days_part, time_part) = match rest.split_once('T') {
        Some((d, t)) => (d, t),
        None => (rest, ""),
    };
    let days: f64 = match days_part.strip_suffix('D') {
        Some(d) => d.parse().ok()?,
        None if days_part.is_empty() => 0.0,
        None => return None,
    };
    let mut seconds = 0.0;
    let mut number = String::new();
    for c in time_part.chars() {
        match c {
            'H' | 'M' | 'S' => {
                let n: f64 = number.parse().ok()?;
                seconds += n * match c {
                    'H' => 3600.0,
                    'M' => 60.0,
                    _ => 1.0,
                };
                number.clear();
            }
            _ => number.push(c),
        }
    }
    Some(days + seconds / 86_400.0)
}

/// Pads every row to the widest one, then drops trailing empty rows and trailing empty cells.
fn finish_grid(mut grid: Vec<Vec<Value>>) -> Vec<Vec<Value>> {
    for row in grid.iter_mut() {
        while matches!(row.last(), Some(Value::Null)) {
            row.pop();
        }
    }
    while grid.last().is_some_and(|r| r.is_empty()) {
        grid.pop();
    }
    let width = grid.iter().map(Vec::len).max().unwrap_or(0);
    for row in grid.iter_mut() {
        row.resize(width, Value::Null);
    }
    grid
}

// ----- Formulas: PhpSpreadsheet's Reader\Ods\FormulaTranslator::convertToExcelFormulaValue -----

/// One element of a pattern for `match_tokens`.
#[derive(Clone, Copy)]
enum Tok {
    /// A literal character.
    Lit(char),
    /// An optional literal character (`\$?`), tried with the character first.
    Opt(char),
    /// `[^.]+` (greedy, at least one), captured as group `n` (0-based).
    Run(usize),
}

/// Backtracking match of `toks` at `pos`. Captures are written into `caps`.
fn match_tokens(toks: &[Tok], chars: &[char], pos: usize, caps: &mut [(usize, usize)]) -> Option<usize> {
    let Some((first, rest)) = toks.split_first() else {
        return Some(pos);
    };
    match *first {
        Tok::Lit(c) => {
            if chars.get(pos) == Some(&c) {
                match_tokens(rest, chars, pos + 1, caps)
            } else {
                None
            }
        }
        Tok::Opt(c) => {
            if chars.get(pos) == Some(&c) {
                if let Some(end) = match_tokens(rest, chars, pos + 1, caps) {
                    return Some(end);
                }
            }
            match_tokens(rest, chars, pos, caps)
        }
        Tok::Run(n) => {
            let mut max = 0;
            while pos + max < chars.len() && chars[pos + max] != '.' {
                max += 1;
            }
            for k in (1..=max).rev() {
                caps[n] = (pos, pos + k);
                if let Some(end) = match_tokens(rest, chars, pos + k, caps) {
                    return Some(end);
                }
            }
            None
        }
    }
}

/// `preg_replace` with one pattern: each non-overlapping match is replaced by `build(captures)`.
fn replace_pattern(chars: &[char], toks: &[Tok], groups: usize, build: &dyn Fn(&[String]) -> String) -> Vec<char> {
    let mut out: Vec<char> = Vec::new();
    let mut i = 0;
    while i < chars.len() {
        let mut caps = vec![(0usize, 0usize); groups];
        match match_tokens(toks, chars, i, &mut caps) {
            Some(end) if end > i => {
                let texts: Vec<String> = caps.iter().map(|(s, e)| chars[*s..*e].iter().collect()).collect();
                out.extend(build(&texts).chars());
                i = end;
            }
            _ => {
                out.push(chars[i]);
                i += 1;
            }
        }
    }
    out
}

/// The bracket rules of `convertToExcelFormulaValue`, in PHP's order.
fn bracket_rules(chars: Vec<char>) -> Vec<char> {
    use Tok::{Lit, Opt, Run};
    // `\[\$?([^.]+)\.([^.]+):\.([^.]+)\]` -> `$1!$2:$3`
    let c = replace_pattern(
        &chars,
        &[Lit('['), Opt('$'), Run(0), Lit('.'), Run(1), Lit(':'), Lit('.'), Run(2), Lit(']')],
        3,
        &|g| format!("{}!{}:{}", g[0], g[1], g[2]),
    );
    // `\[\$?([^.]+)\.([^.]+)\]` -> `$1!$2`
    let c = replace_pattern(&c, &[Lit('['), Opt('$'), Run(0), Lit('.'), Run(1), Lit(']')], 2, &|g| format!("{}!{}", g[0], g[1]));
    // `\[\.([^.]+):\.([^.]+)\]` -> `$1:$2`
    let c = replace_pattern(&c, &[Lit('['), Lit('.'), Run(0), Lit(':'), Lit('.'), Run(1), Lit(']')], 2, &|g| format!("{}:{}", g[0], g[1]));
    // `\[\.([^.]+)\]` -> `$1`
    replace_pattern(&c, &[Lit('['), Lit('.'), Run(0), Lit(']')], 1, &|g| g[0].clone())
}

/// `replaceQuotedPeriod`: a `.` inside single quotes becomes U+FFFE, restored after the bracket rules.
fn replace_quoted_period(chars: &[char]) -> Vec<char> {
    let mut quoted = false;
    chars
        .iter()
        .map(|&c| {
            if c == '\'' {
                quoted = !quoted;
                c
            } else if c == '.' && quoted {
                '\u{fffe}'
            } else {
                c
            }
        })
        .collect()
}

/// `Calculation::translateSeparator`: `from` becomes `to` while the brace level is above zero.
fn translate_separator(chars: &mut [char], from: char, to: char, level: &mut i64, open: char, close: char) {
    for c in chars.iter_mut() {
        if *c == open {
            *level += 1;
        } else if *c == close {
            *level -= 1;
        } else if *c == from && *level > 0 {
            *c = to;
        }
    }
}

fn eq_ci_at(chars: &[char], i: usize, pat: &str) -> bool {
    let n = pat.chars().count();
    i + n <= chars.len() && chars[i..i + n].iter().zip(pat.chars()).all(|(a, b)| a.eq_ignore_ascii_case(&b))
}

fn is_word(c: char) -> bool {
    c.is_alphanumeric() || c == '_'
}

/// `\b(?<!com[.]microsoft[.])(floor|ceiling)\s*[(]` (case-insensitive) -> `$1.ODS(`.
fn floor_ceiling_rule(chars: &[char]) -> Vec<char> {
    let mut out = Vec::new();
    let mut i = 0;
    while i < chars.len() {
        let boundary = i == 0 || !is_word(chars[i - 1]);
        let after_com = i >= 14 && eq_ci_at(chars, i - 14, "com.microsoft.");
        if boundary && !after_com {
            if let Some((word_len, paren)) = floor_word_at(chars, i) {
                out.extend(chars[i..i + word_len].iter());
                out.extend(".ODS(".chars());
                i = paren + 1;
                continue;
            }
        }
        out.push(chars[i]);
        i += 1;
    }
    out
}

/// `(floor|ceiling)\s*[(]` at `i`: (length of the word, index of the `(`).
fn floor_word_at(chars: &[char], i: usize) -> Option<(usize, usize)> {
    for word in ["floor", "ceiling"] {
        if eq_ci_at(chars, i, word) {
            let mut k = i + word.len();
            while k < chars.len() && chars[k].is_whitespace() {
                k += 1;
            }
            if chars.get(k) == Some(&'(') {
                return Some((word.len(), k));
            }
        }
    }
    None
}

/// Turns the formula of an ODS `table:formula` (`of:=SUM([.A1:.A2])`) into Excel syntax (`=SUM(A1:A2)`).
pub fn formula_from_ods(of_formula: &str) -> String {
    // PHP: substr($f, strpos($f, ':=') + 1); a missing `:=` gives the text after the first character.
    let body = match of_formula.find(":=") {
        Some(i) => &of_formula[i + 1..],
        None => of_formula.char_indices().nth(1).map_or("", |(i, _)| &of_formula[i..]),
    };
    let segments: Vec<&str> = body.split('"').collect();
    let mut level_fn = 0i64;
    let mut level_matrix = 0i64;
    let mut out: Vec<String> = Vec::with_capacity(segments.len());
    for (index, segment) in segments.iter().enumerate() {
        if index % 2 == 1 {
            out.push(segment.to_string());
            continue;
        }
        let chars: Vec<char> = segment.chars().collect();
        let chars = replace_quoted_period(&chars);
        let mut chars = bracket_rules(chars);
        for c in chars.iter_mut() {
            if *c == '\u{fffe}' {
                *c = '.';
            }
        }
        // Defined names (`$$`) are not used by Laravel-Excel's exports; the marker is removed as PHP does.
        let mut chars: Vec<char> = chars.iter().collect::<String>().replace("$$", "").chars().collect();
        translate_separator(&mut chars, ';', ',', &mut level_fn, '(', ')');
        translate_separator(&mut chars, ';', ',', &mut level_matrix, '{', '}');
        translate_separator(&mut chars, '|', ';', &mut level_matrix, '{', '}');
        let chars = floor_ceiling_rule(&chars);
        let mut text = String::new();
        let mut i = 0;
        while i < chars.len() {
            if eq_ci_at(&chars, i, "COM.MICROSOFT.") {
                i += "COM.MICROSOFT.".len();
            } else {
                text.push(chars[i]);
                i += 1;
            }
        }
        out.push(text);
    }
    out.join("\"")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn values_follow_laravel_import_rules() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"><office:body><office:spreadsheet>
<table:table table:name="Manual"><table:table-row>
<table:table-cell office:value-type="date" office:date-value="2023-01-15"><text:p>15/01/2023</text:p></table:table-cell>
<table:table-cell office:value-type="time" office:time-value="PT12H00M00S"><text:p>12:00</text:p></table:table-cell>
<table:table-cell office:value-type="percentage" office:value="0.25"><text:p>25%</text:p></table:table-cell>
<table:table-cell office:value-type="string"><text:p>a<text:s text:c="3"/>b<text:tab/>c<text:line-break/>d</text:p></table:table-cell>
<table:table-cell office:value-type="string"><text:p>first</text:p><text:p>second</text:p></table:table-cell>
<table:table-cell office:value-type="float" office:value="4" table:number-columns-repeated="3"><text:p>4</text:p></table:table-cell>
<table:table-cell/>
<table:table-cell office:value-type="string"><text:p>end &amp; more</text:p></table:table-cell>
</table:table-row>
<table:table-row table:number-rows-repeated="2"><table:table-cell/></table:table-row>
<table:table-row><table:table-cell office:value-type="float" office:value="1.0E-3"><text:p>0.001</text:p></table:table-cell>
<table:table-cell office:value-type="string"><text:p><text:span>sp</text:span>an</text:p></table:table-cell>
<table:table-cell table:formula="of:=[.A1]+1" office:value-type="float" office:value="46001"><text:p>46001</text:p></table:table-cell>
</table:table-row></table:table>
</office:spreadsheet></office:body></office:document-content>"#;
        let sheets = read_content(xml).unwrap();
        let grid = &sheets[0].1;
        assert_eq!(grid[0][0], Value::Int(44941));
        assert_eq!(grid[0][1], Value::Float(0.5));
        assert_eq!(grid[0][2], Value::Float(0.25));
        assert_eq!(grid[0][3], Value::Str("a   bc\nd".into()));
        assert_eq!(grid[0][4], Value::Str("first\nsecond".into()));
        assert_eq!(&grid[0][5..8], &[Value::Int(4), Value::Int(4), Value::Int(4)]);
        assert_eq!(grid[0][8], Value::Null);
        assert_eq!(grid[0][9], Value::Str("end & more".into()));
        assert!(grid[1].iter().all(|v| *v == Value::Null));
        assert_eq!(grid[3][0], Value::Float(0.001));
        assert_eq!(grid[3][1], Value::Str("span".into()));
        assert_eq!(grid[3][2], Value::Str("=A1+1".into()));
    }

    #[test]
    fn empty_sheets_and_rows_keep_their_place() {
        let xml = r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"><office:body><office:spreadsheet>
<table:table table:name="Empty"/>
<table:table table:name="Second"><table:table-row/><table:table-row><table:table-cell office:value-type="string"><text:p>x</text:p></table:table-cell></table:table-row></table:table>
</office:spreadsheet></office:body></office:document-content>"#;
        let sheets = read_content(xml).unwrap();
        assert_eq!(sheets.len(), 2);
        assert_eq!(sheets[0], ("Empty".to_string(), Vec::new()));
        assert_eq!(sheets[1].1, vec![vec![Value::Null], vec![Value::Str("x".into())]]);
    }

    #[test]
    fn formulas_read_back_like_phpspreadsheet() {
        // Pairs are (ODS formula written by PhpSpreadsheet's Writer\Ods\Formula, text read back by its
        // Reader\Ods\FormulaTranslator), from PHP 8.3 with PhpSpreadsheet 5.13.
        let cases: &[(&str, &str)] = &[
            ("of:=1+2", "=1+2"),
            ("of:=SUM([.A1:.A2])", "=SUM(A1:A2)"),
            ("of:=[.A1]&\"<x>\"", "=A1&\"<x>\""),
            ("of:=['Sheet2'.A1]+[.B2]", "='Sheet2'!A1+B2"),
            ("of:=['My Sheet'.$B$3]", "='My Sheet'!$B$3"),
            ("of:=COM.MICROSOFT.CEILING.MATH([.A1])", "=CEILING.MATH(A1)"),
            ("of:=COM.MICROSOFT.ceiling([.A1])", "=ceiling(A1)"),
            ("of:=COM.MICROSOFT.FLOOR([.A1];2)", "=FLOOR(A1,2)"),
            ("of:=FLOOR([.A1])", "=FLOOR.ODS(A1)"),
            ("of:=COM.MICROSOFT.CEILING.PRECISE([.A1])", "=CEILING.PRECISE(A1)"),
            ("of:=\"A1\"&[.B2]", "=\"A1\"&B2"),
            ("of:=\"a\"\"b\"&[.C3]", "=\"a\"\"b\"&C3"),
            ("of:=[.A1:.B2]", "=A1:B2"),
            ("of:=[.$A$1]", "=$A$1"),
            ("of:=[.XFD1048576]", "=XFD1048576"),
            ("of:=A1x", "=A1x"),
            ("of:=ABCD1", "=ABCD1"),
            ("of:=LOG10([.A1])", "=LOG10(A1)"),
            ("of:=A1.5", "=A1.5"),
            ("of:=['it''s'.A1]+1", "='it''s'!A1+1"),
            ("of:=\"unterminated&[.A1]", "=\"unterminated&[.A1]"),
            ("of:=['Sheet1'.A1:['Sheet1'.B2]", "=['Sheet1'.A1:'Sheet1'!B2"),
            ("of:=[.AB1]*Sheet ['2'.C3]", "=AB1*Sheet '2'!C3"),
            ("of:=[.A1];[.B2]", "=A1;B2"),
            ("of:=SUM([.A1];[.B2];[.C3])", "=SUM(A1,B2,C3)"),
            ("of:=IF([.A1]>0;\"yes\";\"no\")", "=IF(A1>0,\"yes\",\"no\")"),
            ("of:=[.$A1]+[.A$1]", "=$A1+A$1"),
            ("of:=[.A1]+1", "=A1+1"),
            ("of:=['Data'.A1]&['Data'.B2]", "='Data'!A1&'Data'!B2"),
            ("of:=['a''b'.C4]", "='a''b'!C4"),
            ("of:=[.A1:A", "=[.A1:A"),
            ("of:=abc", "=abc"),
            ("of:=INDIRECT(\"A1\")", "=INDIRECT(\"A1\")"),
            ("of:=[.A1] [.A2]", "=A1 A2"),
            ("of:=[.A]+[.A1048577]", "=A+A1048577"),
            ("of:=['Sheet1'.$A$1:.$B$2]", "='Sheet1'!$A$1:$B$2"),
            ("of:=Ä1+[.B2]", "=Ä1+B2"),
            ("of:=[.A1]+é2", "=A1+é2"),
            ("of:=1+\"\"", "=1+\"\""),
            ("of:=\"\"\"\"&[.A1]", "=\"\"\"\"&A1"),
        ];
        for (input, expected) in cases {
            assert_eq!(formula_from_ods(input), *expected, "input {input}");
        }
    }

    #[test]
    fn ods_export_round_trips_through_the_importer() {
        use crate::export::{export_workbook, Export, Format};
        struct Sheet;
        impl Export for Sheet {
            fn rows(&self) -> Vec<Vec<Value>> {
                vec![
                    vec![Value::Str("Name".into()), Value::Int(3), Value::Float(2.5), Value::Bool(true)],
                    vec![Value::Str("a  b\nline".into()), Value::Null, Value::Str("=SUM(A1:A2)".into()), Value::Str("007".into())],
                ]
            }
        }
        let bytes = export_workbook(&[&Sheet], Format::Ods).unwrap();
        let sheets = read_ods_sheets(&bytes).unwrap();
        assert_eq!(sheets[0].1, vec![
            vec![Value::Str("Name".into()), Value::Int(3), Value::Float(2.5), Value::Bool(true)],
            vec![Value::Str("a  b\nline".into()), Value::Null, Value::Str("=SUM(A1:A2)".into()), Value::Str("007".into())],
        ]);
    }

    #[test]
    fn empty_cells_at_the_end_of_a_row_are_not_materialised() {
        let xml = r#"<office:document-content xmlns:office="o" xmlns:table="t" xmlns:text="x"><office:body><office:spreadsheet><table:table table:name="S"><table:table-row><table:table-cell office:value-type="string"><text:p>a</text:p></table:table-cell><table:table-cell table:number-columns-repeated="1000000000"/></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#;
        let sheets = read_content(xml).unwrap();
        assert_eq!(sheets[0].1, vec![vec![Value::Str("a".into())]]);
    }

}
