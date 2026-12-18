use crate::column::Column;
use crate::value::Value;
use std::io::{Read, Write};

/// `config/excel.php` csv settings: `delimiter`, `enclosure`, `use_bom`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CsvOptions {
    pub delimiter: u8,
    pub enclosure: u8,
    /// Write a UTF-8 byte-order mark at the start of the file.
    pub use_bom: bool,
    /// Reading only: pick the delimiter from the first line (`test_auto_detect`).
    /// When true, `delimiter` is ignored for reading.
    pub auto_detect: bool,
    /// Line ending for written rows: CRLF when true, LF otherwise. Defaults to the platform
    /// (`cfg!(windows)`), matching `line_ending => PHP_EOL` in config/excel.php.
    pub crlf: bool,
}

impl Default for CsvOptions {
    fn default() -> Self {
        CsvOptions {
            delimiter: b',',
            enclosure: b'"',
            use_bom: false,
            auto_detect: false,
            crlf: cfg!(windows),
        }
    }
}

/// Row terminator for written CSV (CRLF or LF, see `CsvOptions::crlf`).
pub(crate) fn terminator(opts: &CsvOptions) -> csv::Terminator {
    if opts.crlf { csv::Terminator::CRLF } else { csv::Terminator::Any(b'\n') }
}

/// The platform line ending that the default `CsvOptions` writes (PHP_EOL). Test helper.
#[cfg(test)]
pub(crate) fn platform_eol() -> &'static str {
    if cfg!(windows) { "\r\n" } else { "\n" }
}

pub(crate) const UTF8_BOM: &[u8] = &[0xEF, 0xBB, 0xBF];

impl CsvOptions {
    /// Rejects settings that would silently corrupt the file: a delimiter equal to the
    /// enclosure, or a line break used as delimiter or enclosure.
    pub fn validate(&self) -> csv::Result<()> {
        let bad = |b: u8| b == b'\n' || b == b'\r';
        if self.delimiter == self.enclosure {
            return Err(invalid("csv delimiter and enclosure must differ"));
        }
        if bad(self.delimiter) || bad(self.enclosure) {
            return Err(invalid("csv delimiter and enclosure cannot be a line break"));
        }
        Ok(())
    }
}

fn invalid(msg: &str) -> csv::Error {
    csv::Error::from(std::io::Error::new(std::io::ErrorKind::InvalidInput, msg))
}

/// Writes rows of values as CSV, applying column casts when `columns` is given.
/// `chunk_size` only controls how many rows are converted per batch, mirroring the
/// PHP `chunk(1000)` append behaviour; output is identical for any chunk size.
pub fn write_csv<W: Write>(
    writer: W,
    headings: Option<&[String]>,
    columns: Option<&[Column]>,
    rows: &[Vec<Value>],
    chunk_size: usize,
) -> csv::Result<()> {
    write_csv_with(writer, headings, columns, rows, chunk_size, CsvOptions::default())
}

/// `write_csv` with explicit delimiter, enclosure and BOM settings.
pub fn write_csv_with<W: Write>(
    mut writer: W,
    headings: Option<&[String]>,
    columns: Option<&[Column]>,
    rows: &[Vec<Value>],
    chunk_size: usize,
    opts: CsvOptions,
) -> csv::Result<()> {
    opts.validate()?;
    if opts.use_bom {
        writer.write_all(UTF8_BOM)?;
    }
    let mut wtr = csv::WriterBuilder::new()
        .delimiter(opts.delimiter)
        .quote(opts.enclosure)
        .terminator(terminator(&opts))
        .flexible(true)
        // PhpSpreadsheet's CSV writer sets enclosureRequired, so every field is quoted.
        .quote_style(csv::QuoteStyle::Always)
        .from_writer(writer);
    if let Some(h) = headings {
        wtr.write_record(h)?;
    }
    let chunk = chunk_size.max(1);
    for batch in rows.chunks(chunk) {
        for row in batch {
            let record: Vec<String> = match columns {
                Some(cols) => cols
                    .iter()
                    .enumerate()
                    .map(|(i, c)| {
                        let v = row.get(i).cloned().unwrap_or(Value::Null);
                        cell_text(&c.to_excel(&v))
                    })
                    .collect(),
                None => row.iter().map(cell_text).collect(),
            };
            wtr.write_record(&record)?;
        }
    }
    wtr.flush()?;
    Ok(())
}

/// The text PhpSpreadsheet's CSV writer gives a cell: a boolean is `TRUE` or `FALSE` (its formatted value),
/// everything else as `Value::to_text` (the PHP `(string)` cast).
pub fn cell_text(value: &Value) -> String {
    match value {
        Value::Bool(true) => "TRUE".to_string(),
        Value::Bool(false) => "FALSE".to_string(),
        other => other.to_text(),
    }
}

/// Reads CSV into a grid of string values (`Value::Str`). Empty fields stay `''`.
pub fn read_csv<R: Read>(reader: R) -> csv::Result<Vec<Vec<Value>>> {
    read_csv_with(reader, CsvOptions::default())
}

/// PhpSpreadsheet `Reader\Csv\Delimiter::POTENTIAL_DELIMITERS`, in its tie-break order.
const CANDIDATES: [u8; 7] = *b",;\t|: ~";

/// Reads one logical line the way PhpSpreadsheet's `getNextLine` does: the raw line, with every
/// quoted span removed; if a quote is still open, the next physical line is appended.
/// Returns `None` at end of input while a quote is still open (the partial line is dropped).
fn next_logical_line(body: &[u8], pos: &mut usize, enclosure: u8) -> Option<Vec<u8>> {
    if *pos >= body.len() {
        return None;
    }
    let mut acc: Vec<u8> = Vec::new();
    loop {
        if *pos >= body.len() {
            return None;
        }
        let end = body[*pos..].iter().position(|b| *b == b'\n').map_or(body.len(), |i| *pos + i + 1);
        acc.extend_from_slice(&body[*pos..end]);
        *pos = end;
        acc = strip_enclosed(&acc, enclosure);
        if !acc.contains(&enclosure) {
            return if acc.is_empty() { None } else { Some(acc) };
        }
    }
}

/// Removes `enc...enc` spans that lie on one line (`.` does not cross `\n`), skipping quotes
/// escaped with a backslash. An opener with no closer on its line is left in place.
fn strip_enclosed(line: &[u8], enclosure: u8) -> Vec<u8> {
    let escaped = |i: usize| i > 0 && line[i - 1] == b'\\';
    let mut out = Vec::with_capacity(line.len());
    let mut i = 0;
    while i < line.len() {
        if line[i] == enclosure && !escaped(i) {
            // PhpSpreadsheet's pattern has the `s` flag: a quoted span may cross line breaks.
            let closer = (i + 1..line.len()).find(|&j| line[j] == enclosure && !escaped(j));
            match closer {
                Some(j) => {
                    i = j + 1;
                    continue;
                }
                None => {
                    out.extend_from_slice(&line[i..]);
                    return out;
                }
            }
        }
        out.push(line[i]);
        i += 1;
    }
    out
}

/// Detects the delimiter exactly as PhpSpreadsheet's `Reader\Csv\Delimiter::infer()` does:
/// count each candidate per line (quoted text excluded, first 999 lines), take the median,
/// skip candidates whose median is 0, and pick the smallest mean squared deviation from the
/// median. Ties go to the earlier candidate. With no candidate, `,` is returned.
pub fn detect_delimiter(body: &[u8], enclosure: u8) -> u8 {
    let mut counts: Vec<Vec<usize>> = vec![Vec::new(); CANDIDATES.len()];
    let mut pos = 0usize;
    // PhpSpreadsheet: `while (($line = getNextLine()) !== false && (++$numberLines < 1000))`.
    // Line 1000 is read and not counted, but `numberLines` ends at 1000.
    let mut number_lines = 0usize;
    while let Some(line) = next_logical_line(body, &mut pos, enclosure) {
        number_lines += 1;
        if number_lines >= 1000 {
            number_lines = 1000;
            break;
        }
        for (k, cand) in CANDIDATES.iter().enumerate() {
            counts[k].push(line.iter().filter(|b| *b == cand).count());
        }
    }

    let mut best: Option<(usize, f64)> = None;
    for (k, series) in counts.iter().enumerate() {
        let mut sorted = series.clone();
        sorted.sort_unstable();
        let at = |i: i64| -> f64 {
            if i < 0 {
                0.0
            } else {
                sorted.get(i as usize).map_or(0.0, |v| *v as f64)
            }
        };
        let mid = ((number_lines as i64) - 1).div_euclid(2);
        let median = if number_lines % 2 == 1 {
            at(mid)
        } else {
            (at(mid) + at(mid + 1)) / 2.0
        };
        if median == 0.0 || sorted.is_empty() {
            continue;
        }
        let msd = sorted.iter().map(|v| (*v as f64 - median).powi(2)).sum::<f64>() / sorted.len() as f64;
        match best {
            Some((_, b)) if msd >= b => {}
            _ => best = Some((k, msd)),
        }
    }
    match best {
        Some((k, _)) => CANDIDATES[k],
        None => b',',
    }
}

/// `read_csv` with explicit delimiter and enclosure. A leading UTF-8 BOM is always removed,
/// so the first heading is not corrupted.
/// PhpSpreadsheet's `DefaultValueBinder`, as a CSV field is read: an empty field is an empty cell, and text
/// that reads as a plain number becomes a number. Anything else stays text (PORTING-RUST.md §49).
fn bind_field(field: &str) -> Value {
    if field.is_empty() {
        return Value::Null;
    }
    // `convertBoolean` (Reader/Csv.php): `true` and `false` in any case are booleans.
    if field.eq_ignore_ascii_case("true") {
        return Value::Bool(true);
    }
    if field.eq_ignore_ascii_case("false") {
        return Value::Bool(false);
    }
    plain_number(field).unwrap_or_else(|| Value::Str(field.to_string()))
}

/// `dataTypeForValue` for text: `^[+-]?(\d+\.?\d*|\d*\.?\d+)([Ee][-+]?[0-2]?\d{1,3})?$`, with no leading
/// zero (`007`, `0e5`; but `0.5` is fine), no more than 15 digits unless it has a point or exponent,
/// and a finite value. An integer literal is an `Int`, as `0 + $value` gives in PHP; anything else a `Float`.
fn plain_number(text: &str) -> Option<Value> {
    let body = match text.as_bytes().first() {
        Some(b'+' | b'-') => &text[1..],
        _ => text,
    };
    if body.len() > 1 && body.starts_with('0') && !body.starts_with("0.") {
        return None;
    }
    let (mantissa, exponent) = match body.find(['e', 'E']) {
        Some(i) => (&body[..i], Some(&body[i + 1..])),
        None => (body, None),
    };
    let digits_and_points = mantissa.chars().all(|c| c.is_ascii_digit() || c == '.');
    if !digits_and_points || mantissa.matches('.').count() > 1 || !mantissa.chars().any(|c| c.is_ascii_digit()) {
        return None;
    }
    if let Some(exp) = exponent {
        let exp = exp.strip_prefix(['+', '-']).unwrap_or(exp);
        let ok = exp.chars().all(|c| c.is_ascii_digit())
            && (1..=4).contains(&exp.len())
            && (exp.len() < 4 || exp.as_bytes()[0] <= b'2');
        if !ok {
            return None;
        }
    }
    let value: f64 = text.parse().ok()?;
    if !value.is_finite() {
        return None;
    }
    let has_point_or_exponent = mantissa.contains('.') || exponent.is_some();
    if !has_point_or_exponent {
        if value.abs() > 999_999_999_999_999.0 {
            return None;
        }
        if let Ok(int) = text.parse::<i64>() {
            return Some(Value::Int(int));
        }
    }
    Some(Value::Float(value))
}

pub fn read_csv_with<R: Read>(mut reader: R, opts: CsvOptions) -> csv::Result<Vec<Vec<Value>>> {
    opts.validate()?;
    let mut bytes = Vec::new();
    reader.read_to_end(&mut bytes)?;
    // A UTF-16 byte order mark is decoded to UTF-8 first (`guessEncodingBom`).
    let decoded: Vec<u8>;
    let body: &[u8] = if let Some(rest) = bytes.strip_prefix(&[0xFF, 0xFE]) {
        let units: Vec<u16> = rest.as_chunks::<2>().0.iter().map(|c| u16::from_le_bytes(*c)).collect();
        decoded = String::from_utf16_lossy(&units).into_bytes();
        &decoded
    } else if let Some(rest) = bytes.strip_prefix(&[0xFE, 0xFF]) {
        let units: Vec<u16> = rest.as_chunks::<2>().0.iter().map(|c| u16::from_be_bytes(*c)).collect();
        decoded = String::from_utf16_lossy(&units).into_bytes();
        &decoded
    } else {
        bytes.strip_prefix(UTF8_BOM).unwrap_or(&bytes)
    };
    // `checkSeparator`: a first line `sep=X` names the delimiter and is not data.
    let first_end = body.iter().position(|b| *b == b'\n').map_or(body.len(), |i| i + 1);
    let mut first = &body[..first_end];
    while let [rest @ .., b'\r' | b'\n'] = first {
        first = rest;
    }
    let (sep_delimiter, body) = if first.len() == 5 && first[..4].eq_ignore_ascii_case(b"sep=") {
        (Some(first[4]), &body[first_end..])
    } else {
        (None, body)
    };
    let delimiter = if let Some(d) = sep_delimiter {
        d
    } else if opts.auto_detect {
        detect_delimiter(body, opts.enclosure)
    } else {
        opts.delimiter
    };
    let mut rdr = csv::ReaderBuilder::new()
        .has_headers(false)
        .flexible(true)
        .delimiter(delimiter)
        .quote(opts.enclosure)
        .from_reader(body);
    // The csv crate skips blank lines; fgetcsv returns [null] for each, so each one is a row.
    let mut grid = Vec::new();
    let mut record = csv::StringRecord::new();
    let mut before = 0usize; // byte offset where the previous record's terminator ends
    // The reader's position stops after the `\r` of a CRLF, so a `\n` left there belongs to that record.
    let end_of_record = |end: usize| if body.get(end) == Some(&b'\n') && end > 0 && body[end - 1] == b'\r' { end + 1 } else { end };
    while rdr.read_record(&mut record)? {
        // The record's position includes the blank lines before its content, so the content starts after them.
        let mut content = record.position().map_or(before, |p| p.byte() as usize);
        while content < body.len() && matches!(body[content], b'\r' | b'\n') {
            content += 1;
        }
        for _ in 0..body[before.min(content)..content].iter().filter(|b| **b == b'\n').count() {
            grid.push(vec![Value::Null]);
        }
        grid.push(record.iter().map(bind_field).collect());
        before = end_of_record(rdr.position().byte() as usize);
    }
    for _ in 0..body[before.min(body.len())..].iter().filter(|b| **b == b'\n').count() {
        grid.push(vec![Value::Null]);
    }
    Ok(grid)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::column::ColumnKind;

    #[test]
    fn csv_fields_bind_like_phpspreadsheet_default_value_binder() {
        let int = |i| Value::Int(i);
        let float = |f| Value::Float(f);
        assert_eq!(bind_field(""), Value::Null);
        assert_eq!(bind_field("1"), int(1));
        assert_eq!(bind_field("+5"), int(5));
        assert_eq!(bind_field("-0"), int(0));
        assert_eq!(bind_field("1.0"), float(1.0));
        assert_eq!(bind_field("0.5"), float(0.5));
        assert_eq!(bind_field("1e3"), float(1000.0));
        assert_eq!(bind_field("1e-3"), float(0.001));
        assert_eq!(bind_field("5e100"), float(5e100));
        assert_eq!(bind_field("123456789012345"), int(123_456_789_012_345));
        // Leading zeros, 16+ digits without a point, and non-numbers stay text.
        assert_eq!(bind_field("007"), Value::Str("007".into()));
        assert_eq!(bind_field("0e5"), Value::Str("0e5".into()));
        assert_eq!(bind_field("1234567890123456"), Value::Str("1234567890123456".into()));
        assert_eq!(bind_field("1e1000"), Value::Str("1e1000".into()));
        assert_eq!(bind_field(" 1"), Value::Str(" 1".into()));
        assert_eq!(bind_field("1,5"), Value::Str("1,5".into()));
        assert_eq!(bind_field("+-1"), Value::Str("+-1".into()));
        assert_eq!(bind_field("."), Value::Str(".".into()));
        assert_eq!(bind_field("1e5000"), Value::Str("1e5000".into()));
    }

    #[test]
    fn line_ending_follows_option_and_platform_default() {
        // PHP writes `line_ending => PHP_EOL`: LF on Linux, CRLF on Windows.
        assert_eq!(CsvOptions::default().crlf, cfg!(windows));
        let rows = vec![vec![Value::Str("a".into())], vec![Value::Str("b".into())]];
        let mut lf = Vec::new();
        write_csv_with(&mut lf, None, None, &rows, 10, CsvOptions { crlf: false, ..CsvOptions::default() }).unwrap();
        assert_eq!(lf, b"\"a\"\n\"b\"\n");
        let mut crlf = Vec::new();
        write_csv_with(&mut crlf, None, None, &rows, 10, CsvOptions { crlf: true, ..CsvOptions::default() }).unwrap();
        assert_eq!(crlf, b"\"a\"\r\n\"b\"\r\n");
    }

    #[test]
    fn semicolon_delimiter_bom_and_enclosure() {
        let opts = CsvOptions {
            delimiter: b';',
            enclosure: b'\'',
            use_bom: true,
            auto_detect: false,
            crlf: false,
        };
        let headings = vec!["Name".to_string(), "Note".to_string()];
        let rows = vec![vec![Value::Str("Ann".into()), Value::Str("a;b".into())]];
        let mut buf = Vec::new();
        write_csv_with(&mut buf, Some(&headings), None, &rows, 10, opts).unwrap();
        assert!(buf.starts_with(UTF8_BOM));
        assert_eq!(
            String::from_utf8(buf[3..].to_vec()).unwrap(),
            "'Name';'Note'\n'Ann';'a;b'\n"
        );
        let grid = read_csv_with(buf.as_slice(), opts).unwrap();
        assert_eq!(grid[0][0], Value::Str("Name".into()));
        assert_eq!(grid[1][1], Value::Str("a;b".into()));
    }

    #[test]
    fn detection_matches_phpspreadsheet_delimiter_infer() {
        // Expected values are the output of PhpSpreadsheet's Reader\Csv\Delimiter::infer()
        // (vendor/phpoffice/phpspreadsheet 5.13.0) on the same inputs.
        let cases: &[(&str, &str, char)] = &[
            ("semi", "Name;Qty\nAnn;3\n", ';'),
            ("comma", "Name,Qty\nAnn,3\n", ','),
            ("tab", "Name\tQty\nAnn\t3\n", '\t'),
            ("pipe", "a|b|c\n1|2|3\n", '|'),
            ("tie_comma_semi", "a,b;c\n1,2;3\n", ','),
            ("tie_semi_tab", "Name;City\tState\nAnn;X\tY\n", ';'),
            ("tie_tab_comma", "Name\tCity, State\nAnn\tX, Y\n", ','),
            ("single", "Name\nAnn\n", ','),
            ("quoted_semi", "\"a;b\",c\n", ','),
            ("mid_quote", "Size 5\" wide;Qty;Note\n1;2;3\n", ','),
            ("blank_first", "\r\n\r\na|b|c\n", ','),
            ("multiline_quoted", "\"Name\nline2\";Qty\nAnn;3\n", ';'),
            ("space_sep", "a b c\n1 2 3\n", ' '),
            ("colon", "k:v\nx:y\n", ':'),
            ("tilde", "a~b\n", '~'),
            ("bom_semi", "\u{feff}Name;Qty\nAnn;3\n", ';'),
            ("empty_file", "", ','),
            ("trailing_delims", "Name;Qty;;;\nAnn;3;;;\n", ';'),
        ];
        for (name, body, want) in cases {
            let got = detect_delimiter(body.as_bytes(), b'"') as char;
            assert_eq!(got, *want, "case {}", name);
        }
    }

    #[test]
    fn auto_detect_picks_the_delimiter_outside_quotes() {
        assert_eq!(detect_delimiter(b"Name;Qty\nAnn;3\n", b'"'), b';');
        assert_eq!(detect_delimiter(b"\"a;b;c\",d\n", b'"'), b',');
        assert_eq!(detect_delimiter(b"a\tb\n", b'"'), b'\t');
        assert_eq!(detect_delimiter(b"single\n", b'"'), b',');
        // Blank lines count as zero-occurrence lines, so `|` has median 0 and is skipped (PHP agrees).
        assert_eq!(detect_delimiter(b"\r\n\r\na|b|c\n", b'"'), b',');
        assert_eq!(detect_delimiter(b"Size 5\" wide;Qty;Note\n1;2;3\n", b'"'), b',');
        assert_eq!(detect_delimiter(b"\"Name\nline2\";Qty\nAnn;3\n", b'"'), b';');
        assert_eq!(detect_delimiter(b"\t\t\nName;Qty\nAnn;3\n", b'"'), b';');
        // One line: tab and comma both have zero deviation, and `,` comes first (PHP agrees).
        assert_eq!(detect_delimiter(b"Name\tCity\tA, B\n", b'"'), b',');
        let opts = CsvOptions { auto_detect: true, ..CsvOptions::default() };
        let grid = read_csv_with(&b"Name;Qty\nAnn;3\n"[..], opts).unwrap();
        assert_eq!(grid[0], vec![Value::Str("Name".into()), Value::Str("Qty".into())]);
    }

    #[test]
    fn invalid_csv_options_are_errors_not_corruption() {
        let same = CsvOptions { delimiter: b'"', enclosure: b'"', ..CsvOptions::default() };
        let newline = CsvOptions { delimiter: b'\n', ..CsvOptions::default() };
        let mut buf = Vec::new();
        let rows = vec![vec![Value::Str("a".into())]];
        assert!(write_csv_with(&mut buf, None, None, &rows, 1, same).is_err());
        assert!(write_csv_with(&mut buf, None, None, &rows, 1, newline).is_err());
        assert!(read_csv_with(&b"a,b\n"[..], newline).is_err());
    }

    #[test]
    fn roundtrip_with_headings_and_columns() {
        let cols = vec![
            Column::make("Name", ColumnKind::Text),
            Column::make("Qty", ColumnKind::Number),
        ];
        let headings = vec!["Name".to_string(), "Qty".to_string()];
        let rows = vec![
            vec![Value::Str("Ann".into()), Value::Str("3".into())],
            vec![Value::Str("Bob".into()), Value::Str("x".into())],
        ];
        let mut buf = Vec::new();
        write_csv(&mut buf, Some(&headings), Some(&cols), &rows, 1).unwrap();
        let text = String::from_utf8(buf.clone()).unwrap();
        // PhpSpreadsheet quotes every field (enclosureRequired), so the output is fully quoted.
        let nl = platform_eol();
        assert_eq!(text, format!("\"Name\",\"Qty\"{nl}\"Ann\",\"3\"{nl}\"Bob\",\"0\"{nl}"));

        let grid = read_csv(buf.as_slice()).unwrap();
        assert_eq!(grid.len(), 3);
        assert_eq!(grid[1][0], Value::Str("Ann".into()));
    }

    #[test]
    fn blank_lines_are_rows_as_fgetcsv_gives_them() {
        // A blank line between records is a [null] row, so the next record keeps its line number.
        let grid = read_csv("Name,Qty\nAnn,1\n\nBob,2\n".as_bytes()).unwrap();
        assert_eq!(grid.len(), 4);
        assert_eq!(grid[2], vec![Value::Null]);
        assert_eq!(grid[3][0], Value::Str("Bob".into()));
        // A CRLF file has no blank rows of its own.
        assert_eq!(read_csv(b"a,b\r\nc,d\r\n".as_slice()).unwrap().len(), 2);
    }

    #[test]
    fn true_and_false_are_booleans_and_sep_line_names_the_delimiter() {
        assert_eq!(bind_field("TRUE"), Value::Bool(true));
        assert_eq!(bind_field("false"), Value::Bool(false));
        let grid = read_csv("sep=;\nName;Qty\nAnn;3\n".as_bytes()).unwrap();
        assert_eq!(grid, vec![vec![Value::Str("Name".into()), Value::Str("Qty".into())], vec![Value::Str("Ann".into()), Value::Int(3)]]);
    }

    #[test]
    fn utf16_byte_order_mark_is_decoded() {
        let mut bytes = vec![0xFF, 0xFE];
        for unit in "Name,Qty\nÄnn,3\n".encode_utf16() {
            bytes.extend_from_slice(&unit.to_le_bytes());
        }
        let grid = read_csv(bytes.as_slice()).unwrap();
        assert_eq!(grid[1], vec![Value::Str("Änn".into()), Value::Int(3)]);
    }
}
