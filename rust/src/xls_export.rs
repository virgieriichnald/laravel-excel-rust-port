//! XLS export (`Excel::XLS`): a BIFF8 workbook stream in an OLE2 compound file, laid out as PhpSpreadsheet's
//! `Writer\Xls` does (record order, COLINFO widths in 1/256 character, SST continued every 8224 bytes).
//! Values, formulas, hyperlinks, styles and pictures: comments are not written (PORTING-RUST.md §44, §47, §53, §66).

use crate::style::CellStyle;
use crate::value::Value;
use crate::xls_styles::{Styles, CELL_XF};
use crate::xlsx_io::CellLink;
use crate::xls_escher;
use std::collections::{BTreeMap, HashMap};
use std::io::{Cursor, Write};

/// Excel's limits for BIFF8: 65536 rows, 256 columns, 32767 characters per cell.
const MAX_ROWS: usize = 65_536;
const MAX_COLS: usize = 256;
const MAX_CHARS: usize = 32_767;
/// The largest record data BIFF8 allows before CONTINUE records are needed.
const MAX_RECORD: usize = 8_224;

// Record types (BIFF8).
const BOF: u16 = 0x0809;
const EOF: u16 = 0x000A;
const WINDOW1: u16 = 0x003D;
const FONT: u16 = 0x0031;
const XF: u16 = 0x00E0;
const FORMAT: u16 = 0x041E;
const PALETTE: u16 = 0x0092;
const BLANK: u16 = 0x0201;
const PROTECT: u16 = 0x0012;
const PASSWORD: u16 = 0x0013;
const HPAGEBREAK: u16 = 0x001B;
const NAME: u16 = 0x0018;
const EXTERNSHEET: u16 = 0x0017;
const SUPBOOK: u16 = 0x01AE;
const STYLE: u16 = 0x0293;
const BOUNDSHEET: u16 = 0x0085;
const SST: u16 = 0x00FC;
const COLINFO: u16 = 0x007D;
const DEFCOLWIDTH: u16 = 0x0055;
const DIMENSIONS: u16 = 0x0200;
const WINDOW2: u16 = 0x023E;
const PANE: u16 = 0x0041;
const SELECTION: u16 = 0x001D;
const NUMBER: u16 = 0x0203;
const BOOLERR: u16 = 0x0205;
const LABELSST: u16 = 0x00FD;
const FORMULA: u16 = 0x0006;
const HLINK: u16 = 0x01B8;
const CONTINUE: u16 = 0x003C;

/// The undocumented parts PhpSpreadsheet's `Writer\Xls` writes in every hyperlink record (`writeUrlWeb`).
const HLINK_CLSID_1: [u8; 20] = [0xD0, 0xC9, 0xEA, 0x79, 0xF9, 0xBA, 0xCE, 0x11, 0x8C, 0x82, 0x00, 0xAA, 0x00, 0x4B, 0xA9, 0x0B, 0x02, 0, 0, 0];
const HLINK_CLSID_2: [u8; 16] = [0xE0, 0xC9, 0xEA, 0x79, 0xF9, 0xBA, 0xCE, 0x11, 0x8C, 0x82, 0x00, 0xAA, 0x00, 0x4B, 0xA9, 0x0B];
/// Option flags for a link to a file or URL, without a text part.
const HLINK_FILE_OR_URL: u32 = 0x03;

/// The width PhpSpreadsheet gives a column of the Calibri 11 default font.
const DEFAULT_COL_WIDTH: f64 = 9.140_625;

/// A sheet to write: its title (already cleaned by the caller), its values (`grid[0]` is row 1) and its
/// column widths in characters, by 1-based column.
pub struct XlsSheet {
    pub title: String,
    pub grid: Vec<Vec<Value>>,
    pub column_widths: Vec<(usize, f64)>,
    /// Hyperlinks, by 1-based row and column. Only the URL is written; the cell keeps its value.
    pub links: Vec<CellLink>,
    /// The top-left cell of the scrolling region, 1-based (row, column). `(1, 1)` freezes nothing.
    pub freeze: Option<(usize, usize)>,
    /// Cell styles by 1-based (row, column), merged as the XLSX writer merges them (`xlsx_io::cell_styles_of`).
    pub cell_styles: BTreeMap<(usize, usize), CellStyle>,
    /// The number format of each 1-based column; a later entry for a column wins.
    pub column_formats: Vec<(usize, String)>,
    /// `WithSheetProtection`: `Some(password)` protects; `Some(None)` protects without a password.
    pub protection: Option<Option<String>>,
    /// `WithPageBreaks`: rows (1-based) that get a page break.
    pub page_breaks: Vec<usize>,
    /// `WithPrintArea`: (first row, first column, last row, last column), 1-based.
    pub print_area: Option<(usize, usize, usize, usize)>,
    /// `WithDrawings`: the pictures of the sheet, anchored and ready to be written as Escher records.
    pub pictures: Vec<xls_escher::Picture>,
}

/// Writes the workbook as an XLS file. Errors name what Excel cannot store.
pub fn write_xls(sheets: &[XlsSheet]) -> Result<Vec<u8>, String> {
    let stream = workbook_stream(sheets)?;
    let mut cf = cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))
        .map_err(|e| format!("compound file: {e}"))?;
    {
        let mut workbook = cf.create_stream("/Workbook").map_err(|e| format!("compound file: {e}"))?;
        workbook.write_all(&stream).map_err(|e| format!("compound file: {e}"))?;
    }
    cf.flush().map_err(|e| format!("compound file: {e}"))?;
    Ok(cf.into_inner().into_inner())
}

/// The `MSODRAWINGGROUP` record, split with `CONTINUE` records when its body is longer than one record
/// (the stored pictures are in it). PhpSpreadsheet writes it as one record, with a length that is cut to 16 bits.
fn drawing_group_records(body: &[u8]) -> Vec<u8> {
    let mut out = Vec::new();
    let first = body.len().min(MAX_RECORD);
    record(&mut out, xls_escher::MSODRAWINGGROUP, &body[..first]);
    for part in body[first..].chunks(MAX_RECORD) {
        record(&mut out, CONTINUE, part);
    }
    out
}

/// The records of the print areas: an internal SUPBOOK and an EXTERNSHEET entry per sheet, then one built-in
/// `Print_Area` name for each sheet that has a print area (`Writer\Xls\Workbook::writeAllDefinedNamesBiff8`).
/// Nothing is written when no sheet has a print area.
fn print_area_records(sheets: &[XlsSheet]) -> Vec<u8> {
    let mut out = Vec::new();
    if sheets.iter().all(|s| s.print_area.is_none()) {
        return out;
    }
    let mut supbook = Vec::with_capacity(4);
    supbook.extend_from_slice(&(sheets.len() as u16).to_le_bytes());
    supbook.extend_from_slice(&0x0401u16.to_le_bytes()); // the internal workbook
    record(&mut out, SUPBOOK, &supbook);
    let mut externsheet = Vec::with_capacity(2 + 6 * sheets.len());
    externsheet.extend_from_slice(&(sheets.len() as u16).to_le_bytes());
    for i in 0..sheets.len() as u16 {
        externsheet.extend_from_slice(&0u16.to_le_bytes()); // the internal SUPBOOK
        externsheet.extend_from_slice(&i.to_le_bytes());
        externsheet.extend_from_slice(&i.to_le_bytes());
    }
    record(&mut out, EXTERNSHEET, &externsheet);
    for (i, sheet) in sheets.iter().enumerate() {
        let Some((r1, c1, r2, c2)) = sheet.print_area else { continue };
        // ptgArea3d: the sheet's external reference index, then the rows and columns, 0-based.
        let mut formula = vec![0x3B];
        for v in [i as u16, (r1 - 1) as u16, (r2 - 1) as u16, (c1 - 1) as u16, (c2 - 1) as u16] {
            formula.extend_from_slice(&v.to_le_bytes());
        }
        let mut data = Vec::with_capacity(14 + 2 + formula.len());
        data.extend_from_slice(&0x0020u16.to_le_bytes()); // built-in name
        data.push(0); // no shortcut key
        data.push(1); // one character in the name
        data.extend_from_slice(&(formula.len() as u16).to_le_bytes());
        data.extend_from_slice(&0u16.to_le_bytes()); // unused
        data.extend_from_slice(&((i + 1) as u16).to_le_bytes()); // the sheet the name applies to, 1-based
        data.extend_from_slice(&[0, 0, 0, 0]); // reserved
        data.extend_from_slice(&[0x00, 0x06]); // the Print_Area built-in name (flags, then the character)
        data.extend_from_slice(&formula);
        record(&mut out, NAME, &data);
    }
    out
}

/// The `Workbook` stream: globals (with the shared string table), then one substream per sheet.
fn workbook_stream(sheets: &[XlsSheet]) -> Result<Vec<u8>, String> {
    let mut sst = Sst::default();
    let mut styles = Styles::new();
    let picture_lists: Vec<&[xls_escher::Picture]> = sheets.iter().map(|s| s.pictures.as_slice()).collect();
    let drawings = xls_escher::drawing_records(&picture_lists);
    let mut bodies = Vec::with_capacity(sheets.len());
    for (sheet, parts) in sheets.iter().zip(&drawings.sheets) {
        bodies.push(sheet_body(sheet, parts, &mut sst, &mut styles)?);
    }
    let drawing_group = match &drawings.group {
        Some(body) => drawing_group_records(body),
        None => Vec::new(),
    };

    let mut head = Vec::new();
    record(&mut head, BOF, &bof(0x0005));
    record(&mut head, WINDOW1, &window1());
    for data in styles.font_records() {
        record(&mut head, FONT, &data);
    }
    for data in styles.format_records() {
        record(&mut head, FORMAT, &data);
    }
    for _ in 0..15 {
        record(&mut head, XF, &xf(0xFFF5));
    }
    record(&mut head, XF, &xf(0x0001));
    for data in styles.xf_records() {
        record(&mut head, XF, &data);
    }
    record(&mut head, STYLE, &[0x00, 0x80, 0x00, 0xFF]);
    record(&mut head, PALETTE, &styles.palette_record());

    // BOUNDSHEET records hold the absolute stream position of each sheet. Their size does not depend on the
    // position, so they are sized first and then written with the real positions.
    let names: Vec<&str> = sheets.iter().map(|s| s.title.as_str()).collect();
    // Each record is its 4-byte header plus the data from `boundsheet`.
    let boundsheet_len: usize = names.iter().map(|n| 4 + boundsheet(0, n).len()).sum();
    let sst_bytes = sst_records(&sst);
    let defined_names = print_area_records(sheets);
    let tail_len = 4; // EOF: its header only, no data
    let globals_len = head.len() + boundsheet_len + defined_names.len() + drawing_group.len() + sst_bytes.len() + tail_len;

    let mut position = globals_len;
    for (name, body) in names.iter().zip(&bodies) {
        record(&mut head, BOUNDSHEET, &boundsheet(position as u32, name));
        position += body.len();
    }
    // SUPBOOK, EXTERNSHEET and the print areas come after the sheets, before the shared strings (PhpSpreadsheet's order).
    head.extend_from_slice(&defined_names);
    head.extend_from_slice(&drawing_group);
    head.extend_from_slice(&sst_bytes);
    record(&mut head, EOF, &[]);
    debug_assert_eq!(head.len(), globals_len);

    let mut out = head;
    for body in bodies {
        out.extend_from_slice(&body);
    }
    Ok(out)
}

/// One sheet's substream: BOF, column widths, dimensions, window, the cells, EOF.
/// PhpSpreadsheet's default sheet password hash (`Shared\PasswordHasher::defaultHashPassword`): the 16-bit
/// verifier of the ISO write-protection method, which the PASSWORD record holds.
fn legacy_password_hash(password: &str) -> u16 {
    let bytes = password.as_bytes();
    let mut array = Vec::with_capacity(bytes.len() + 1);
    array.push(bytes.len() as u8);
    array.extend_from_slice(bytes);
    let mut verifier: u32 = 0;
    for &byte in array.iter().rev() {
        let intermediate1 = u32::from(verifier & 0x4000 != 0);
        let intermediate2 = (2 * verifier) & 0x7FFF;
        verifier = (intermediate1 | intermediate2) ^ u32::from(byte);
    }
    verifier ^= 0xCE4B;
    verifier as u16
}

fn sheet_body(sheet: &XlsSheet, drawings: &[(Vec<u8>, Vec<u8>)], sst: &mut Sst, styles: &mut Styles) -> Result<Vec<u8>, String> {
    if sheet.grid.len() > MAX_ROWS {
        return Err(format!("sheet \"{}\" has more than {} rows", sheet.title, MAX_ROWS));
    }
    let max_cols = sheet.grid.iter().map(Vec::len).max().unwrap_or(0);
    if max_cols > MAX_COLS {
        return Err(format!("sheet \"{}\" has more than {} columns", sheet.title, MAX_COLS));
    }

    let mut out = Vec::new();
    record(&mut out, BOF, &bof(0x0010));
    if let Some(password) = &sheet.protection {
        // PROTECT, then PASSWORD with the legacy hash, as PhpSpreadsheet writes them (`Writer\Xls\Worksheet`).
        record(&mut out, PROTECT, &1u16.to_le_bytes());
        if let Some(password) = password {
            record(&mut out, PASSWORD, &legacy_password_hash(password).to_le_bytes());
        }
    }
    // Always written, as PhpSpreadsheet does: the default width of 8 characters.
    record(&mut out, DEFCOLWIDTH, &8u16.to_le_bytes());

    // PhpSpreadsheet writes a COLINFO for every column up to the last one in use, at the default width
    // (9.140625 for the Calibri 11 default font) unless the column has its own width. Widths are in
    // characters times 256, truncated to 16 bits.
    let widths: HashMap<usize, f64> = sheet.column_widths.iter().copied().filter(|&(c, _)| (1..=MAX_COLS).contains(&c)).collect();
    let last_col = max_cols.max(widths.keys().copied().max().unwrap_or(0));
    for col in 0..last_col {
        let width = widths.get(&(col + 1)).copied().unwrap_or(DEFAULT_COL_WIDTH);
        let coldx = (width * 256.0) as u16;
        let mut data = Vec::with_capacity(12);
        data.extend_from_slice(&(col as u16).to_le_bytes());
        data.extend_from_slice(&(col as u16).to_le_bytes());
        data.extend_from_slice(&coldx.to_le_bytes());
        data.extend_from_slice(&CELL_XF.to_le_bytes());
        data.extend_from_slice(&[0; 4]); // flags and reserved
        record(&mut out, COLINFO, &data);
    }

    let mut dims = Vec::with_capacity(14);
    dims.extend_from_slice(&0u32.to_le_bytes());
    dims.extend_from_slice(&(sheet.grid.len() as u32).to_le_bytes());
    dims.extend_from_slice(&0u16.to_le_bytes());
    dims.extend_from_slice(&(max_cols as u16).to_le_bytes());
    dims.extend_from_slice(&0u16.to_le_bytes());
    record(&mut out, DIMENSIONS, &dims);
    // HORIZONTALPAGEBREAKS: unique rows, sorted; a break at row 0 is dropped, as PhpSpreadsheet does. Each break
    // covers every column (0 to 255).
    let breaks: std::collections::BTreeSet<usize> = sheet.page_breaks.iter().copied().filter(|&r| r > 0).collect();
    if !breaks.is_empty() {
        let mut data = Vec::with_capacity(2 + 6 * breaks.len());
        data.extend_from_slice(&(breaks.len() as u16).to_le_bytes());
        for row in breaks {
            data.extend_from_slice(&(row as u16).to_le_bytes());
            data.extend_from_slice(&0u16.to_le_bytes());
            data.extend_from_slice(&0x00FFu16.to_le_bytes());
        }
        record(&mut out, HPAGEBREAK, &data);
    }
    let freeze = sheet.freeze.filter(|&(row, col)| row > 1 || col > 1);
    record(&mut out, WINDOW2, &window2(freeze.is_some()));
    if let Some((row, col)) = freeze {
        // PANE, then SELECTION, in the order PhpSpreadsheet writes them (`Writer\Xls\Worksheet`).
        let (x, y) = ((col - 1) as u16, (row - 1) as u16);
        // The active pane: the bottom or right pane of the frozen split (`writePanes`).
        let active: u8 = match (x == 0, y == 0) {
            (true, true) => 3,
            (true, false) => 2,
            (false, true) => 1,
            (false, false) => 0,
        };
        let mut pane = Vec::with_capacity(10);
        for v in [x, y, y, x, active as u16] {
            pane.extend_from_slice(&v.to_le_bytes());
        }
        record(&mut out, PANE, &pane);
        // The selection is A1 in the active pane, as PhpSpreadsheet writes it.
        let mut selection = Vec::with_capacity(15);
        selection.push(active);
        for v in [0u16, 0, 0, 1, 0, 0] {
            selection.extend_from_slice(&v.to_le_bytes());
        }
        selection.extend_from_slice(&[0, 0]);
        record(&mut out, SELECTION, &selection);
    }

    // The number format of a column, by 1-based column (a later entry wins, as in the XLSX writer).
    let column_format: HashMap<usize, &str> = sheet
        .column_formats
        .iter()
        .filter(|(c, _)| (1..=MAX_COLS).contains(c))
        .map(|(c, code)| (*c, code.as_str()))
        .collect();
    // Styled cells, and the cells of a formatted column up to the widest data row (PhpSpreadsheet formats the
    // whole column, empty cells included), are written as BLANK records when they hold no value.
    let mut styled: std::collections::BTreeSet<(usize, usize)> = sheet.cell_styles.keys().copied().collect();
    for &col in column_format.keys().filter(|&&c| c <= max_cols) {
        for row in 1..=sheet.grid.len() {
            styled.insert((row, col));
        }
    }
    let last_row = sheet.grid.len().max(styled.iter().next_back().map_or(0, |&(r, _)| r));
    let xf_at = |row1: usize, col1: usize, styles: &mut Styles| -> Result<u16, String> {
        let style = sheet.cell_styles.get(&(row1, col1));
        let format = style.and_then(|s| s.number_format.as_deref()).or(column_format.get(&col1).copied());
        let default = CellStyle::default();
        styles.xf_for(style.unwrap_or(&default), format)
    };
    for r in 0..last_row {
        let row1 = r + 1;
        // The row's cells in column order: values, then blank styled cells where no value is.
        let mut cells: BTreeMap<usize, Option<&Value>> = BTreeMap::new();
        if let Some(row) = sheet.grid.get(r) {
            for (c, value) in row.iter().enumerate() {
                if *value != Value::Null {
                    cells.insert(c, Some(value));
                }
            }
        }
        for &(_, col1) in styled.range((row1, 0)..(row1 + 1, 0)) {
            cells.entry(col1 - 1).or_insert(None);
        }
        for (c, value) in cells {
            let xf = xf_at(row1, c + 1, styles)?;
            let (row16, col16) = (r as u16, c as u16);
            match value {
                None => {
                    let mut data = Vec::with_capacity(6);
                    data.extend_from_slice(&row16.to_le_bytes());
                    data.extend_from_slice(&col16.to_le_bytes());
                    data.extend_from_slice(&xf.to_le_bytes());
                    record(&mut out, BLANK, &data);
                }
                Some(value) => write_value(&mut out, sst, row16, col16, value, xf)?,
            }
        }
    }
    for link in &sheet.links {
        if link.url.is_empty() || link.row == 0 || link.col == 0 || link.row > MAX_ROWS || link.col > MAX_COLS {
            continue;
        }
        hlink(&mut out, (link.row - 1) as u16, (link.col - 1) as u16, &link.url)?;
    }
    // Each picture: its part of the drawing, then its object record.
    for (escher, object) in drawings {
        record(&mut out, xls_escher::MSODRAWING, escher);
        record(&mut out, xls_escher::OBJ, object);
    }
    record(&mut out, EOF, &[]);
    Ok(out)
}

/// The record of one value cell: a BOOLERR, NUMBER, FORMULA or LABELSST record, with its XF.
fn write_value(out: &mut Vec<u8>, sst: &mut Sst, row16: u16, col16: u16, value: &Value, xf: u16) -> Result<(), String> {
    match value {
        Value::Null => {}
        Value::Bool(b) => {
            let mut data = Vec::with_capacity(8);
            data.extend_from_slice(&row16.to_le_bytes());
            data.extend_from_slice(&col16.to_le_bytes());
            data.extend_from_slice(&xf.to_le_bytes());
            data.extend_from_slice(&[u8::from(*b), 0]);
            record(out, BOOLERR, &data);
        }
        Value::Int(i) => number(out, row16, col16, *i as f64, xf)?,
        Value::Float(f) => number(out, row16, col16, *f, xf)?,
        Value::Str(s) => {
            if let Some(tokens) = formula_tokens(s) {
                formula(out, row16, col16, &tokens, xf);
                return Ok(());
            }
            if utf16_len(s) > MAX_CHARS {
                return Err(format!("a cell has more than {} characters", MAX_CHARS));
            }
            let index = sst.index_of(s);
            let mut data = Vec::with_capacity(10);
            data.extend_from_slice(&row16.to_le_bytes());
            data.extend_from_slice(&col16.to_le_bytes());
            data.extend_from_slice(&xf.to_le_bytes());
            data.extend_from_slice(&index.to_le_bytes());
            record(out, LABELSST, &data);
        }
    }
    Ok(())
}

/// One `HLINK` record for a cell. PhpSpreadsheet writes every URL this way, including `internal:` ones:
/// its check for those is a pattern whose delimiter is `[`, so it never matches (PORTING-RUST.md §53).
/// The URL is UTF-16 with a zero terminator, where PhpSpreadsheet splits it byte by byte.
fn hlink(out: &mut Vec<u8>, row: u16, col: u16, url: &str) -> Result<(), String> {
    let mut text: Vec<u8> = url.encode_utf16().flat_map(|u| u.to_le_bytes()).collect();
    text.extend_from_slice(&[0, 0]);
    let mut data = Vec::with_capacity(52 + text.len());
    data.extend_from_slice(&row.to_le_bytes());
    data.extend_from_slice(&row.to_le_bytes());
    data.extend_from_slice(&col.to_le_bytes());
    data.extend_from_slice(&col.to_le_bytes());
    data.extend_from_slice(&HLINK_CLSID_1);
    data.extend_from_slice(&HLINK_FILE_OR_URL.to_le_bytes());
    data.extend_from_slice(&HLINK_CLSID_2);
    data.extend_from_slice(&(text.len() as u32).to_le_bytes());
    data.extend_from_slice(&text);
    if data.len() > MAX_RECORD {
        return Err(format!("a hyperlink is longer than {} bytes", MAX_RECORD - 52));
    }
    record(out, HLINK, &data);
    Ok(())
}

/// The ptg tokens of a formula cell (text starting with `=`), or `None` when the cell is not a formula or
/// the formula cannot be encoded: such a formula is written as its text.
fn formula_tokens(text: &str) -> Option<Vec<u8>> {
    let body = crate::ods_export::formula_body(text)?;
    let tokens = crate::xls_formula::encode(body).ok()?;
    // The FORMULA record's fixed part is 22 bytes.
    (tokens.len() + 22 <= MAX_RECORD).then_some(tokens)
}

/// A FORMULA record. The cached result is 0, as nothing is calculated when the file is written.
fn formula(out: &mut Vec<u8>, row: u16, col: u16, tokens: &[u8], xf: u16) {
    let mut data = Vec::with_capacity(22 + tokens.len());
    data.extend_from_slice(&row.to_le_bytes());
    data.extend_from_slice(&col.to_le_bytes());
    data.extend_from_slice(&xf.to_le_bytes());
    data.extend_from_slice(&0f64.to_le_bytes());
    data.extend_from_slice(&0x0003u16.to_le_bytes()); // option flags, as PhpSpreadsheet writes them
    data.extend_from_slice(&0u32.to_le_bytes());
    data.extend_from_slice(&(tokens.len() as u16).to_le_bytes());
    data.extend_from_slice(tokens);
    record(out, FORMULA, &data);
}

fn number(out: &mut Vec<u8>, row: u16, col: u16, value: f64, xf: u16) -> Result<(), String> {
    if !value.is_finite() {
        return Err("a cell holds a number that Excel cannot store (NAN or INF)".to_string());
    }
    let mut data = Vec::with_capacity(14);
    data.extend_from_slice(&row.to_le_bytes());
    data.extend_from_slice(&col.to_le_bytes());
    data.extend_from_slice(&xf.to_le_bytes());
    data.extend_from_slice(&value.to_le_bytes());
    record(out, NUMBER, &data);
    Ok(())
}

/// The record header (type, length) and its data. Only used for records under `MAX_RECORD`.
fn record(out: &mut Vec<u8>, typ: u16, data: &[u8]) {
    out.extend_from_slice(&typ.to_le_bytes());
    out.extend_from_slice(&(data.len() as u16).to_le_bytes());
    out.extend_from_slice(data);
}

fn bof(kind: u16) -> Vec<u8> {
    let mut data = Vec::with_capacity(16);
    data.extend_from_slice(&0x0600u16.to_le_bytes()); // BIFF8
    data.extend_from_slice(&kind.to_le_bytes());
    data.extend_from_slice(&0x0DBBu16.to_le_bytes()); // build
    data.extend_from_slice(&0x07CCu16.to_le_bytes()); // year 1996
    data.extend_from_slice(&0x0000_00C1u32.to_le_bytes());
    data.extend_from_slice(&0x0000_0006u32.to_le_bytes());
    data
}

fn window1() -> Vec<u8> {
    let mut data = Vec::with_capacity(18);
    for v in [0u16, 0, 0x3840, 0x1C40, 0x0038, 0, 0, 1, 0x0258] {
        data.extend_from_slice(&v.to_le_bytes());
    }
    data
}

fn window2(frozen: bool) -> Vec<u8> {
    let mut data = Vec::with_capacity(18);
    // grbit: gridlines, row/column headers, zeros, selected and active; bit 3 when panes are frozen.
    let grbit: u16 = 0x06B6 | if frozen { 0x0008 } else { 0 };
    data.extend_from_slice(&grbit.to_le_bytes());
    data.extend_from_slice(&0u16.to_le_bytes()); // top row
    data.extend_from_slice(&0u16.to_le_bytes()); // left column
    data.extend_from_slice(&0x0000_0040u32.to_le_bytes()); // header colour
    data.extend_from_slice(&[0; 10]); // zoom scales (0 = 100%) and reserved: 18 bytes, as writeWindow2
    data
}

/// An XF record of 20 bytes: font 0, format 0, the protection/parent word, and no borders or pattern.
fn xf(protection_and_parent: u16) -> Vec<u8> {
    let mut data = Vec::with_capacity(20);
    data.extend_from_slice(&0u16.to_le_bytes()); // font
    data.extend_from_slice(&0u16.to_le_bytes()); // format (General)
    data.extend_from_slice(&protection_and_parent.to_le_bytes());
    data.extend_from_slice(&[0, 0, 0, 0]); // alignment, rotation, indent, used attributes
    data.extend_from_slice(&[0; 8]); // borders
    data.extend_from_slice(&[0; 2]); // pattern
    data
}

fn boundsheet(position: u32, name: &str) -> Vec<u8> {
    let mut data = Vec::new();
    data.extend_from_slice(&position.to_le_bytes());
    data.extend_from_slice(&[0, 0]); // visible, worksheet
    data.extend_from_slice(&short_string(name));
    data
}

/// A ShortXLUnicodeString: one-byte length, option flags (bit 0 = 16-bit characters), characters.
pub(crate) fn short_string(text: &str) -> Vec<u8> {
    let (flags, chars) = encode(text);
    let mut out = Vec::with_capacity(2 + chars.len());
    // The length counts UTF-16 code units, as BIFF does (an emoji is two).
    out.push(text.encode_utf16().count().min(255) as u8);
    out.push(flags);
    out.extend_from_slice(&chars);
    out
}

/// The option flags and the characters of a string: Latin-1 bytes when every character fits, else UTF-16LE.
pub(crate) fn encode(text: &str) -> (u8, Vec<u8>) {
    if text.chars().all(|c| (c as u32) < 256) {
        (0, text.chars().map(|c| c as u8).collect())
    } else {
        (1, text.encode_utf16().flat_map(|u| u.to_le_bytes()).collect())
    }
}

fn utf16_len(text: &str) -> usize {
    text.encode_utf16().count()
}

/// The shared string table: each distinct string once, and the number of cells that refer to strings.
#[derive(Default)]
struct Sst {
    order: Vec<String>,
    index: HashMap<String, u32>,
    references: u32,
}

impl Sst {
    fn index_of(&mut self, text: &str) -> u32 {
        self.references += 1;
        if let Some(&i) = self.index.get(text) {
            return i;
        }
        let i = self.order.len() as u32;
        self.order.push(text.to_string());
        self.index.insert(text.to_string(), i);
        i
    }
}

/// The SST record and its CONTINUE records. A string that does not fit is split across records, and each
/// continuation that starts inside a string repeats that string's option flags, as BIFF8 requires.
fn sst_records(sst: &Sst) -> Vec<u8> {
    let mut out = Vec::new();
    let mut typ = SST;
    let mut rec = Vec::new();
    rec.extend_from_slice(&sst.references.to_le_bytes());
    rec.extend_from_slice(&(sst.order.len() as u32).to_le_bytes());

    let flush = |out: &mut Vec<u8>, typ: u16, rec: &mut Vec<u8>| {
        record(out, typ, rec);
        rec.clear();
    };

    for text in &sst.order {
        let (flags, chars) = encode(text);
        let width = if flags == 1 { 2 } else { 1 };
        let mut header = Vec::with_capacity(3);
        header.extend_from_slice(&(utf16_len(text) as u16).to_le_bytes());
        header.push(flags);

        // The header stays whole: it starts a new record when it would not fit in the current one.
        if MAX_RECORD - rec.len() < header.len() + width {
            flush(&mut out, typ, &mut rec);
            typ = CONTINUE;
        }
        rec.extend_from_slice(&header);

        let mut rest: &[u8] = &chars;
        while !rest.is_empty() {
            let room = MAX_RECORD - rec.len();
            // Whole characters only: a split inside a 16-bit character is not allowed.
            let take = room.min(rest.len()) / width * width;
            if take == 0 {
                flush(&mut out, typ, &mut rec);
                typ = CONTINUE;
                rec.push(flags);
                continue;
            }
            rec.extend_from_slice(&rest[..take]);
            rest = &rest[take..];
            if !rest.is_empty() {
                flush(&mut out, typ, &mut rec);
                typ = CONTINUE;
                rec.push(flags);
            }
        }
    }
    flush(&mut out, typ, &mut rec);
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    fn sheet(title: &str, grid: Vec<Vec<Value>>) -> XlsSheet {
        XlsSheet {
            title: title.into(),
            grid,
            column_widths: Vec::new(),
            links: Vec::new(),
            freeze: None,
            cell_styles: BTreeMap::new(),
            column_formats: Vec::new(),
            protection: None,
            page_breaks: Vec::new(),
            print_area: None,
            pictures: Vec::new(),
        }
    }

    #[test]
    fn workbook_is_a_compound_file_with_a_workbook_stream() {
        let bytes = write_xls(&[sheet("Data", vec![vec![Value::Str("a".into()), Value::Int(1)]])]).unwrap();
        assert_eq!(&bytes[..8], &[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);
        let mut cf = cfb::CompoundFile::open(Cursor::new(bytes)).unwrap();
        let mut stream = Vec::new();
        std::io::Read::read_to_end(&mut cf.open_stream("/Workbook").unwrap(), &mut stream).unwrap();
        // BOF first, globals BOF type 0x0005.
        assert_eq!(&stream[..4], &[0x09, 0x08, 0x10, 0x00]);
        assert_eq!(&stream[4..6], &0x0600u16.to_le_bytes());
        assert_eq!(&stream[6..8], &0x0005u16.to_le_bytes());
    }

    #[test]
    fn long_shared_strings_are_continued_with_flags() {
        // A string longer than one record, and one that starts near a record boundary.
        let long: String = "x".repeat(9_000);
        // Outside Latin-1, so stored as 16-bit characters (10000 bytes).
        let wide: String = "€".repeat(5_000);
        let mut sst = Sst::default();
        sst.index_of("short");
        sst.index_of(&long);
        sst.index_of(&wide);
        let bytes = sst_records(&sst);
        // Walk the records: each record is at most MAX_RECORD bytes, and CONTINUE records follow the SST.
        let mut pos = 0;
        let mut kinds = Vec::new();
        while pos < bytes.len() {
            let typ = u16::from_le_bytes([bytes[pos], bytes[pos + 1]]);
            let len = u16::from_le_bytes([bytes[pos + 2], bytes[pos + 3]]) as usize;
            assert!(len <= MAX_RECORD);
            kinds.push(typ);
            pos += 4 + len;
        }
        assert_eq!(pos, bytes.len());
        assert_eq!(kinds[0], SST);
        assert!(kinds[1..].iter().all(|&t| t == CONTINUE));
        assert!(kinds.len() >= 3);
    }

    #[test]
    fn values_read_back_through_calamine() {
        use calamine::{Data, Reader, Xls};
        let sheets = vec![
            sheet("Sales", vec![vec![Value::Str("Month".into()), Value::Int(10), Value::Bool(true)], vec![Value::Float(2.5), Value::Str("€ tab\there".into())]]),
            sheet("Second", vec![vec![Value::Str("a".into())]]),
        ];
        let bytes = write_xls(&sheets).unwrap();
        let mut book: Xls<_> = Xls::new(Cursor::new(bytes)).unwrap();
        assert_eq!(book.sheet_names(), vec!["Sales".to_string(), "Second".to_string()]);
        let range = book.worksheet_range("Sales").unwrap();
        assert_eq!(range.get_value((0, 0)), Some(&Data::String("Month".into())));
        assert_eq!(range.get_value((0, 1)), Some(&Data::Float(10.0)));
        assert_eq!(range.get_value((0, 2)), Some(&Data::Bool(true)));
        assert_eq!(range.get_value((1, 0)), Some(&Data::Float(2.5)));
        assert_eq!(range.get_value((1, 1)), Some(&Data::String("€ tab\there".into())));
        assert_eq!(book.worksheet_range("Second").unwrap().get_value((0, 0)), Some(&Data::String("a".into())));
    }

    #[test]
    fn formulas_are_written_as_formula_records_and_read_back_as_text() {
        use calamine::{Data, Reader, Xls};
        let grid = vec![
            vec![Value::Int(3), Value::Str("=A1*2".into()), Value::Str("=SUM(A1:B1)".into())],
            vec![Value::Str("=Sheet1!A1".into()), Value::Str("=NOSUCH(1)".into()), Value::Str("=\"€\"&A1".into())],
        ];
        let bytes = write_xls(&[sheet("F", grid)]).unwrap();
        // The encodable formulas are FORMULA records; the others keep their text as a string cell.
        let mut book: Xls<_> = Xls::new(Cursor::new(bytes.clone())).unwrap();
        let formulas = book.worksheet_formula("F").unwrap();
        assert_eq!(formulas.get_value((0, 1)), Some(&"A1*2".to_string()));
        assert_eq!(formulas.get_value((0, 2)), Some(&"SUM(A1:B1)".to_string()));
        assert_eq!(formulas.get_value((1, 2)), Some(&"\"€\"&A1".to_string()));
        let values = book.worksheet_range("F").unwrap();
        assert_eq!(values.get_value((1, 0)), Some(&Data::String("=Sheet1!A1".into())));
        assert_eq!(values.get_value((1, 1)), Some(&Data::String("=NOSUCH(1)".into())));
        // The cached result of a formula record is 0: nothing is calculated when the file is written.
        assert_eq!(values.get_value((0, 1)), Some(&Data::Float(0.0)));
    }

    #[test]
    fn hyperlinks_are_written_as_hlink_records_and_read_back() {
        let mut s = sheet("One", vec![vec![Value::Str("a".into())], vec![Value::Str("b".into())]]);
        s.links = vec![
            CellLink { row: 1, col: 1, url: "https://ok.test/x".into(), tooltip: String::new() },
            CellLink { row: 2, col: 1, url: "internal:One!A1".into(), tooltip: String::new() },
        ];
        let bytes = write_xls(&[s]).unwrap();
        let links = crate::xls_links::read_xls_links(&bytes).unwrap();
        let got: Vec<(usize, usize, &str)> = links[0].iter().map(|l| (l.row, l.col, l.url.as_str())).collect();
        assert_eq!(got, vec![(1, 1, "https://ok.test/x"), (2, 1, "internal:One!A1")]);
    }

    #[test]
    fn hyperlink_longest_url_is_4085_characters() {
        // The HLINK record is 52 bytes of header plus the UTF-16 URL with its terminator: 8224 bytes at most,
        // so a 4085-character URL fits and a 4086-character one does not (PORTING-RUST.md §53).
        let url = |n: usize| format!("https://ok.test/{}", "a".repeat(n - "https://ok.test/".len()));
        let with = |n: usize| {
            let mut s = sheet("One", vec![vec![Value::Str("x".into())]]);
            s.links = vec![CellLink { row: 1, col: 1, url: url(n), tooltip: String::new() }];
            write_xls(&[s])
        };
        assert!(with(4085).is_ok());
        assert!(with(4086).is_err());
    }

    #[test]
    fn freeze_panes_write_window2_pane_and_selection() {
        // PhpSpreadsheet's freezePane('B3') gives PANE x=1, y=2 and the bottom-right pane (0) active (PORTING-RUST.md §63).
        let records = |freeze: Option<(usize, usize)>| {
            let mut s = sheet("One", vec![vec![Value::Str("a".into())]]);
            s.freeze = freeze;
            let mut sst = Sst::default();
            let body = sheet_body(&s, &[], &mut sst, &mut Styles::new()).unwrap();
            let mut found = Vec::new();
            let mut at = 0;
            while at + 4 <= body.len() {
                let typ = u16::from_le_bytes([body[at], body[at + 1]]);
                let len = u16::from_le_bytes([body[at + 2], body[at + 3]]) as usize;
                found.push((typ, body[at + 4..at + 4 + len].to_vec()));
                at += 4 + len;
            }
            found
        };
        let frozen = records(Some((3, 2)));
        let pane = frozen.iter().find(|(t, _)| *t == PANE).expect("PANE record").1.clone();
        let words: Vec<u16> = pane.chunks(2).map(|c| u16::from_le_bytes([c[0], c[1]])).collect();
        assert_eq!(words, vec![1, 2, 2, 1, 0], "x, y, top row, left column, active pane (0 = bottom right)");
        let selection = frozen.iter().find(|(t, _)| *t == SELECTION).expect("SELECTION record").1.clone();
        assert_eq!(selection.len(), 15);
        assert_eq!(selection[0], 0, "the selection is in the active pane");
        let window2 = frozen.iter().find(|(t, _)| *t == WINDOW2).unwrap().1.clone();
        assert_ne!(u16::from_le_bytes([window2[0], window2[1]]) & 0x0008, 0, "fFrozen is set");
        let plain = records(None);
        assert!(plain.iter().all(|(t, _)| *t != PANE && *t != SELECTION));
        let a1 = records(Some((1, 1)));
        assert!(a1.iter().all(|(t, _)| *t != PANE), "(1, 1) freezes nothing");
    }

    #[test]
    fn pictures_are_written_as_escher_records_and_large_groups_are_continued() {
        use calamine::{Reader, Xls};
        // 20 000 bytes of picture: the drawing group is longer than one record, so it needs CONTINUE records.
        let mut data = vec![0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A];
        data.extend(std::iter::repeat_n(7u8, 20_000));
        let anchor = xls_escher::anchor(&HashMap::new(), (2, 2), (0, 0), (40, 40)).unwrap();
        let mut s = sheet("Pics", vec![vec![Value::Str("x".into())]]);
        s.pictures = vec![xls_escher::Picture { blip: xls_escher::Blip::Png, data, anchor }];
        let bytes = write_xls(&[s]).unwrap();
        let mut cf = cfb::CompoundFile::open(Cursor::new(bytes.clone())).unwrap();
        let mut stream = Vec::new();
        std::io::Read::read_to_end(&mut cf.open_stream("/Workbook").unwrap(), &mut stream).unwrap();
        let mut types = Vec::new();
        let mut i = 0;
        while i + 4 <= stream.len() {
            let typ = u16::from_le_bytes([stream[i], stream[i + 1]]);
            let len = u16::from_le_bytes([stream[i + 2], stream[i + 3]]) as usize;
            types.push(typ);
            i += 4 + len;
        }
        let group = types.iter().position(|&t| t == xls_escher::MSODRAWINGGROUP).expect("a drawing group");
        assert_eq!(types[group + 1], CONTINUE, "the group is continued");
        assert!(types.contains(&xls_escher::MSODRAWING) && types.contains(&xls_escher::OBJ));
        // The file still reads: the picture does not change the cells.
        let mut book: Xls<_> = Xls::new(Cursor::new(bytes)).unwrap();
        assert_eq!(book.worksheet_range("Pics").unwrap().get_value((0, 0)), Some(&calamine::Data::String("x".into())));
    }

    #[test]
    fn limits_are_errors() {
        let too_many_rows = sheet("A", vec![Vec::new(); MAX_ROWS + 1]);
        assert!(write_xls(&[too_many_rows]).is_err());
        let too_wide = sheet("A", vec![vec![Value::Null; MAX_COLS + 1]]);
        assert!(write_xls(&[too_wide]).is_err());
        let nan = sheet("A", vec![vec![Value::Float(f64::NAN)]]);
        assert!(write_xls(&[nan]).is_err());
    }
}
