//! ODS export (`Excel::ODS`): an OpenDocument spreadsheet, written as PhpSpreadsheet's `Writer\Ods`
//! writes its cells. The package has `mimetype` first and stored, then the manifest, `content.xml`,
//! `styles.xml`, and `meta.xml`. Cell types follow PhpSpreadsheet: text is `string`, a number is
//! `float` with `office:value`, a boolean is `boolean`, and a string starting with `=` is a formula
//! (`table:formula="of:=..."`, no cached value). Empty cells are written as bare `table:table-cell`.
//!
//! Verified by reading the output back with PhpSpreadsheet's ODS reader and comparing with PHP's file.

use std::io::{Cursor, Write};

use crate::value::Value;

const MIMETYPE: &str = "application/vnd.oasis.opendocument.spreadsheet";

/// The formula of a string value: the text after `=`, for a string longer than one byte that starts
/// with `=` (PhpSpreadsheet's DefaultValueBinder test). `None` for any other string, and for `==`
/// (its body `=` would be an empty formula, which the XLSX writer stores as `<f></f>`).
pub fn formula_body(text: &str) -> Option<&str> {
    if text.len() > 1 {
        text.strip_prefix('=').filter(|body| !body.starts_with('='))
    } else {
        None
    }
}

/// PhpSpreadsheet's `Writer\Ods\Formula::convertFormula` with no defined names and an empty sheet
/// name, as the content writer calls it. Text inside `"..."` is kept. Cell references become
/// `[.A1]`, `['Sheet'.A1]`, or a range `[.A1:.B2]`; commas become `;`; `CEILING`/`FLOOR` get the
/// `COM.MICROSOFT.` prefix. The result always starts with `of:=`.
///
/// The regexes of PhpSpreadsheet are matched by hand here, because the `regex` crate has no
/// lookahead and no other regex dependency is in the project. The quirks of the PHP code are kept:
/// row `0` and sheet `0` count as empty (PHP's `empty()`), so `A0` becomes `[.A]`.
pub fn convert_formula(text: &str) -> String {
    let chars: Vec<char> = text.chars().collect();
    let mut out = String::new();
    for (is_literal, seg) in split_string_literals(&chars) {
        if is_literal {
            out.push_str(&seg);
        } else {
            let refs = convert_cell_refs(&seg.chars().collect::<Vec<_>>());
            let funcs = func_pass(&refs, &[".MATH", ".PRECISE"], false, "COM.MICROSOFT.");
            let funcs = func_pass(&funcs, &[".XCL"], true, "COM.MICROSOFT.");
            let funcs = func_pass(&funcs, &[".ODS"], true, "");
            out.extend(funcs);
        }
    }
    if !out.starts_with('=') {
        out.insert(0, '=');
    }
    format!("of:{out}")
}

/// PHP `empty()` for a string: empty or "0".
fn php_empty(s: &str) -> bool {
    s.is_empty() || s == "0"
}

/// `"(?:[^"]|"")*"` (greedy). Returns the segments, alternating outside text and literals,
/// starting with outside text (possibly empty), as `preg_split` with the capture does.
fn split_string_literals(chars: &[char]) -> Vec<(bool, String)> {
    let mut parts: Vec<(bool, String)> = Vec::new();
    let mut outside = String::new();
    let mut i = 0;
    while i < chars.len() {
        if chars[i] == '"' {
            if let Some(end) = literal_end(chars, i) {
                parts.push((false, std::mem::take(&mut outside)));
                parts.push((true, chars[i..end].iter().collect()));
                i = end;
                continue;
            }
        }
        outside.push(chars[i]);
        i += 1;
    }
    parts.push((false, outside));
    // Keep the PHP shape: outside, literal, outside, ... with the last element outside.
    parts
}

/// End (exclusive) of the string literal that starts at `i`, using the longest match of the regex.
fn literal_end(chars: &[char], i: usize) -> Option<usize> {
    let n = chars.len();
    let mut j = i + 1;
    let mut last_end = None;
    while j < n {
        if chars[j] == '"' {
            last_end = Some(j + 1);
            if j + 1 < n && chars[j + 1] == '"' {
                j += 2;
                continue;
            }
            break;
        }
        j += 1;
    }
    last_end
}

fn is_word(c: char) -> bool {
    c.is_alphanumeric() || c == '_'
}

/// `[^\s\(,!&%^\/\*\+<>=:`-]`
fn unquoted_sheet_char(c: char) -> bool {
    !(c.is_whitespace() || matches!(c, '(' | ',' | '!' | '&' | '%' | '^' | '/' | '*' | '+' | '<' | '>' | '=' | ':' | '`' | '-'))
}

/// The sheet-name part of a reference, before its `!`, at `i`: (name start, name end, index after `!`).
/// The alternatives come in the regex's order: unquoted, single-quoted, double-quoted.
fn sheet_prefixes(chars: &[char], i: usize) -> Vec<(usize, usize, usize)> {
    let n = chars.len();
    let mut out = Vec::new();
    let mut e = i;
    while e < n && unquoted_sheet_char(chars[e]) {
        e += 1;
    }
    if e - i <= 255 && e < n && chars[e] == '!' {
        out.push((i, e, e + 1));
    }
    if i < n && (chars[i] == '\'' || chars[i] == '"') {
        if let Some((name_end, after)) = quoted_prefix_end(chars, i, chars[i]) {
            out.push((i, name_end, after));
        }
    }
    out
}

/// `q(?:[^q]|q[^!])+?q!` from `i`, the quote `q` at `i`. Returns (end of the name, index after `!`).
fn quoted_prefix_end(chars: &[char], i: usize, q: char) -> Option<(usize, usize)> {
    let n = chars.len();
    let mut j = i + 1;
    let mut units = 0usize;
    loop {
        if j >= n {
            return None;
        }
        if chars[j] == q {
            if units >= 1 && j + 1 < n && chars[j + 1] == '!' {
                return Some((j + 1, j + 2));
            }
            if j + 1 < n && chars[j + 1] != '!' {
                j += 2;
                units += 1;
                continue;
            }
            return None;
        }
        j += 1;
        units += 1;
    }
}

struct CellRef {
    start: usize,
    end: usize,
    sheet: String,
    col: String,
    row: String,
}

/// `(\$?\b[a-z]{1,3})(\$?\d{1,7})(?![\w.(])` at `p`. Returns (column text, row text, end).
fn cell_at(chars: &[char], p: usize) -> Option<(String, String, usize)> {
    let n = chars.len();
    let mut j = p;
    if j < n && chars[j] == '$' {
        j += 1;
    }
    if j > 0 && is_word(chars[j - 1]) {
        return None; // no word boundary before the letters
    }
    let letters_start = j;
    let mut k = j;
    while k < n && k - letters_start < 3 && chars[k].is_ascii_alphabetic() {
        k += 1;
    }
    if k == letters_start {
        return None;
    }
    let letters_end = k;
    if k < n && chars[k] == '$' {
        k += 1;
    }
    let mut e = k;
    while e < n && chars[e].is_ascii_digit() {
        e += 1;
    }
    let digits = e - k;
    if digits == 0 || digits > 7 {
        return None;
    }
    if e < n && (is_word(chars[e]) || chars[e] == '.' || chars[e] == '(') {
        return None;
    }
    Some((chars[p..letters_end].iter().collect(), chars[letters_end..e].iter().collect(), e))
}

fn cell_ref_at(chars: &[char], i: usize) -> Option<CellRef> {
    for (name_start, name_end, after) in sheet_prefixes(chars, i) {
        if let Some((col, row, end)) = cell_at(chars, after) {
            let sheet: String = chars[name_start..name_end].iter().collect();
            return Some(CellRef { start: i, end, sheet, col, row });
        }
    }
    cell_at(chars, i).map(|(col, row, end)| CellRef { start: i, end, sheet: String::new(), col, row })
}

/// The cell-reference pass of `convertCellReferences`, for one non-literal segment.
fn convert_cell_refs(chars: &[char]) -> Vec<char> {
    let mut found = Vec::new();
    let mut i = 0;
    while i < chars.len() {
        match cell_ref_at(chars, i) {
            Some(r) => {
                i = r.end;
                found.push(r);
            }
            None => i += 1,
        }
    }
    // Commas become semicolons before the replacements; the lengths do not change.
    let mut f: Vec<char> = chars.iter().map(|&c| if c == ',' { ';' } else { c }).collect();
    for r in found.iter().rev() {
        let sheet = if php_empty(&r.sheet) {
            String::new()
        } else {
            r.sheet.trim_matches('\'').replace("''", "'")
        };
        let prev = if r.start == 0 { f.last().copied() } else { Some(f[r.start - 1]) };
        let mut nr = String::new();
        if !php_empty(&sheet) {
            nr.push_str(&format!("['{}'", sheet.replace('\'', "''")));
        } else if prev != Some(':') {
            nr.push('[');
        }
        nr.push('.');
        nr.push_str(&r.col);
        if !php_empty(&r.row) {
            nr.push_str(&r.row);
        }
        if f.get(r.end).copied() != Some(':') {
            nr.push(']');
        }
        f.splice(r.start..r.end, nr.chars());
    }
    f
}

/// One of the `convertFunctionNames` replacements: `\b(CEILING|FLOOR)` followed by the optional
/// (or required) suffixes and `\s*(`. The output is `prefix` + the name as written + `(`.
fn func_pass(chars: &[char], suffixes: &[&str], required: bool, prefix: &str) -> Vec<char> {
    let n = chars.len();
    let mut out: Vec<char> = Vec::new();
    let mut i = 0;
    'outer: while i < n {
        if i == 0 || !is_word(chars[i - 1]) {
            for word in ["CEILING", "FLOOR"] {
                if let Some(wlen) = eq_ci(chars, i, word) {
                    let mut k = i + wlen;
                    let mut name_len = wlen;
                    let mut suffix_ok = false;
                    for sfx in suffixes {
                        if let Some(slen) = eq_ci(chars, k, sfx) {
                            let after_sfx = k + slen;
                            if skip_ws_then_paren(chars, after_sfx).is_some() {
                                k = after_sfx;
                                // The required suffixes (`.XCL`, `.ODS`) are not part of the name.
                                name_len = if required { wlen } else { wlen + slen };
                                suffix_ok = true;
                                break;
                            }
                        }
                    }
                    if required && !suffix_ok {
                        continue;
                    }
                    if let Some(paren) = skip_ws_then_paren(chars, k) {
                        out.extend(prefix.chars());
                        out.extend(&chars[i..i + name_len]);
                        out.push('(');
                        i = paren + 1;
                        continue 'outer;
                    }
                }
            }
        }
        out.push(chars[i]);
        i += 1;
    }
    out
}

fn eq_ci(chars: &[char], i: usize, pat: &str) -> Option<usize> {
    let len = pat.chars().count();
    if i + len > chars.len() {
        return None;
    }
    let same = chars[i..i + len].iter().zip(pat.chars()).all(|(a, b)| a.eq_ignore_ascii_case(&b));
    same.then_some(len)
}

/// `\s*[(]` from `i`: the index of the `(`.
fn skip_ws_then_paren(chars: &[char], i: usize) -> Option<usize> {
    let mut k = i;
    while k < chars.len() && chars[k].is_whitespace() {
        k += 1;
    }
    (k < chars.len() && chars[k] == '(').then_some(k)
}

fn escape(text: &str) -> String {
    text.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;")
}

/// One `table:table-cell` for a value.
fn cell(value: &Value) -> String {
    match value {
        Value::Null => "<table:table-cell/>".to_string(),
        Value::Bool(b) => {
            let (text, flag) = if *b { ("TRUE", "true") } else { ("FALSE", "false") };
            format!("<table:table-cell office:value-type=\"boolean\" office:boolean-value=\"{flag}\"><text:p>{text}</text:p></table:table-cell>")
        }
        Value::Int(_) | Value::Float(_) => {
            let text = value.to_text();
            format!("<table:table-cell office:value-type=\"float\" office:value=\"{text}\"><text:p>{text}</text:p></table:table-cell>")
        }
        Value::Str(s) if s.is_empty() => "<table:table-cell/>".to_string(),
        Value::Str(s) => match formula_body(s) {
            Some(_) => format!("<table:table-cell table:formula=\"{}\"/>", escape(&convert_formula(s))),
            None => {
                // A line break inside a cell is `text:line-break` in ODF; PhpSpreadsheet writes the newline as text.
                // XML 1.0 cannot hold the control characters; PhpSpreadsheet's Content.php drops them the same way.
                let text: String = s.chars().filter(|c| !is_xml_invalid_control(*c)).collect();
                format!("<table:table-cell office:value-type=\"string\"><text:p>{}</text:p></table:table-cell>", escape(&text))
            }
        },
    }
}

fn content_xml(sheets: &[(String, Vec<Vec<Value>>)]) -> String {
    // No whitespace between elements: PhpSpreadsheet's reader steps from one `table:table` to the
    // next with `next()`, which stops at a text node.
    let mut out = String::new();
    out.push_str("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n");
    out.push_str("<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" office:version=\"1.2\">");
    out.push_str("<office:automatic-styles/><office:body><office:spreadsheet>");
    for (title, grid) in sheets {
        out.push_str(&format!("<table:table table:name=\"{}\">", escape(title)));
        for row in grid {
            out.push_str("<table:table-row>");
            for value in row {
                out.push_str(&cell(value));
            }
            out.push_str("</table:table-row>");
        }
        out.push_str("</table:table>");
    }
    out.push_str("</office:spreadsheet></office:body></office:document-content>");
    out
}

const STYLES_XML: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-styles xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" xmlns:number=\"urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0\" office:version=\"1.2\"><office:styles/><office:automatic-styles/></office:document-styles>\n";

const META_XML: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-meta xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:meta=\"urn:oasis:names:tc:opendocument:xmlns:meta:1.0\" office:version=\"1.2\"><office:meta><meta:generator>laravel_excel_port</meta:generator></office:meta></office:document-meta>\n";

const MANIFEST_XML: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<manifest:manifest xmlns:manifest=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0\" manifest:version=\"1.2\">\n <manifest:file-entry manifest:full-path=\"/\" manifest:version=\"1.2\" manifest:media-type=\"application/vnd.oasis.opendocument.spreadsheet\"/>\n <manifest:file-entry manifest:full-path=\"content.xml\" manifest:media-type=\"text/xml\"/>\n <manifest:file-entry manifest:full-path=\"styles.xml\" manifest:media-type=\"text/xml\"/>\n <manifest:file-entry manifest:full-path=\"meta.xml\" manifest:media-type=\"text/xml\"/>\n</manifest:manifest>\n";

/// The ODS package for `sheets` (title, grid), as bytes.
pub fn write_ods(sheets: &[(String, Vec<Vec<Value>>)]) -> Result<Vec<u8>, zip::result::ZipError> {
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    // The mimetype entry must come first and be stored without compression.
    let stored = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    zip.start_file("mimetype", stored)?;
    zip.write_all(MIMETYPE.as_bytes()).map_err(zip::result::ZipError::Io)?;
    let deflated = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
    for (name, body) in [
        ("META-INF/manifest.xml", MANIFEST_XML.to_string()),
        ("content.xml", content_xml(sheets)),
        ("styles.xml", STYLES_XML.to_string()),
        ("meta.xml", META_XML.to_string()),
    ] {
        zip.start_file(name, deflated)?;
        zip.write_all(body.as_bytes()).map_err(zip::result::ZipError::Io)?;
    }
    Ok(zip.finish()?.into_inner())
}

/// The C0 control characters XML 1.0 forbids (tab, line feed and carriage return are allowed).
fn is_xml_invalid_control(c: char) -> bool {
    matches!(c, '\u{00}'..='\u{08}' | '\u{0B}' | '\u{0C}' | '\u{0E}'..='\u{1F}')
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn formulas_convert_like_phpspreadsheet_ods_formula_writer() {
        // Expected values come from PhpSpreadsheet 5.13 `Writer\Ods\Formula::convertFormula`.
        let cases: &[(&str, &str)] = &[
            ("=1+2", "of:=1+2"),
            ("=SUM(A1:A2)", "of:=SUM([.A1:.A2])"),
            ("=A1&\"<x>\"", "of:=[.A1]&\"<x>\""),
            ("=Sheet2!A1+B2", "of:=['Sheet2'.A1]+[.B2]"),
            ("='My Sheet'!$B$3", "of:=['My Sheet'.$B$3]"),
            ("=CEILING.MATH(A1)", "of:=COM.MICROSOFT.CEILING.MATH([.A1])"),
            ("=ceiling (A1)", "of:=COM.MICROSOFT.ceiling([.A1])"),
            ("=FLOOR.XCL(A1,2)", "of:=COM.MICROSOFT.FLOOR([.A1];2)"),
            ("=FLOOR.ODS(A1)", "of:=FLOOR([.A1])"),
            ("=CEILING.PRECISE(A1)", "of:=COM.MICROSOFT.CEILING.PRECISE([.A1])"),
            ("=\"A1\"&B2", "of:=\"A1\"&[.B2]"),
            ("=\"a\"\"b\"&C3", "of:=\"a\"\"b\"&[.C3]"),
            ("=A1:B2", "of:=[.A1:.B2]"),
            ("=$A$1", "of:=[.$A$1]"),
            ("=XFD1048576", "of:=[.XFD1048576]"),
            ("=A1x", "of:=A1x"),
            ("=ABCD1", "of:=ABCD1"),
            ("=LOG10(A1)", "of:=LOG10([.A1])"),
            ("=A1.5", "of:=A1.5"),
            ("='it''s'!A1+1", "of:=['it''s'.A1]+1"),
            ("=\"unterminated&A1", "of:=\"unterminated&[.A1]"),
            ("=Sheet1!A1:Sheet1!B2", "of:=['Sheet1'.A1:['Sheet1'.B2]"),
            ("=AB1*Sheet 2!C3", "of:=[.AB1]*Sheet ['2'.C3]"),
            ("=A1,B2", "of:=[.A1];[.B2]"),
            ("=SUM(A1,B2;C3)", "of:=SUM([.A1];[.B2];[.C3])"),
            ("=IF(A1>0,\"yes\",\"no\")", "of:=IF([.A1]>0;\"yes\";\"no\")"),
            ("=$A1+A$1", "of:=[.$A1]+[.A$1]"),
            ("=A1+1", "of:=[.A1]+1"),
            ("=Data!A1&Data!B2", "of:=['Data'.A1]&['Data'.B2]"),
            ("='a''b'!C4", "of:=['a''b'.C4]"),
            ("=A1:A", "of:=[.A1:A"),
            ("=abc", "of:=abc"),
            ("=INDIRECT(\"A1\")", "of:=INDIRECT(\"A1\")"),
            ("=A1 A2", "of:=[.A1] [.A2]"),
            ("=A0+A1048577", "of:=[.A]+[.A1048577]"),
            ("=Sheet1!$A$1:$B$2", "of:=['Sheet1'.$A$1:.$B$2]"),
            ("=Ä1+B2", "of:=Ä1+[.B2]"),
            ("=A1+é2", "of:=[.A1]+é2"),
            ("=1+\"\"", "of:=1+\"\""),
            ("=\"\"\"\"&A1", "of:=\"\"\"\"&[.A1]"),
        ];
        for (input, expected) in cases {
            assert_eq!(convert_formula(input), *expected, "input {input}");
        }
    }

    #[test]
    fn cells_follow_phpspreadsheet_types() {
        assert_eq!(cell(&Value::Null), "<table:table-cell/>");
        assert_eq!(cell(&Value::Bool(true)), "<table:table-cell office:value-type=\"boolean\" office:boolean-value=\"true\"><text:p>TRUE</text:p></table:table-cell>");
        assert_eq!(cell(&Value::Int(3)), "<table:table-cell office:value-type=\"float\" office:value=\"3\"><text:p>3</text:p></table:table-cell>");
        assert_eq!(cell(&Value::Str("=1+2".into())), "<table:table-cell table:formula=\"of:=1+2\"/>");
        assert_eq!(cell(&Value::Str("=SUM(A1:A2)".into())), "<table:table-cell table:formula=\"of:=SUM([.A1:.A2])\"/>");
        assert_eq!(cell(&Value::Str("a<b".into())), "<table:table-cell office:value-type=\"string\"><text:p>a&lt;b</text:p></table:table-cell>");
    }
}
