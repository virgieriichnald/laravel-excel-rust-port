//! Export orchestration, mirroring `Writer::export` + `Sheet::export`/`open`/`close`
//! for a single sheet (multi-sheet support is a later step).
//!
//! Supported concerns: `WithHeadings`, `WithMapping`, `WithColumns`, `WithCustomStartCell`, `WithTitle`.
//! Conflicts are reported exactly where PHP throws `ConcernConflictException`.

use crate::column::Column;
use crate::value::Value;
use crate::xlsx_io::{self, XlsxIoError};

/// Output format. Only CSV and XLSX are implemented.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum Format {
    Csv,
    Xlsx,
    /// `Excel::HTML`: one table per sheet (see `html_export`).
    Html,
    /// `Excel::ODS`: an OpenDocument spreadsheet (see `ods_export`).
    Ods,
    /// `Excel::XLS`: a BIFF8 workbook in a compound file (see `xls_export`).
    Xls,
    /// `Excel::DOMPDF`: the HTML export rendered to PDF by `html2pdf-rs` (a dompdf port).
    Pdf,
}

#[derive(Debug)]
pub enum ExportError {
    /// Two concerns that PHP refuses to combine, e.g. `WithColumns` + `WithHeadings`.
    ConcernConflict(&'static str),
    /// `WithCustomStartCell` pointed at row 0 or column 0 (not a valid cell).
    InvalidStartCell(usize, usize),
    /// A column key such as `'B'` or `'B:D'` that is not a valid Excel column range.
    InvalidColumn(String),
    /// A freeze pane that is not a valid cell reference such as `'A2'`.
    InvalidFreezePane(String),
    /// A drawing's coordinates are not a cell (e.g. `"A0"`).
    InvalidDrawingCoordinates(String),
    /// A drawing's image file does not exist.
    DrawingFileNotFound(String),
    /// A picture in an XLS export is neither PNG nor JPEG; PhpSpreadsheet would convert it, Rust does not (§66).
    PictureFormatInXls(String),
    /// A picture in an XLS export starts or ends in a zero-width column, so it has no anchor (§66).
    XlsAnchor(String),
    /// A chart's top-left cell is not a cell (e.g. `"A0"`).
    InvalidChartPosition(String),
    /// A chart series' range is not a cell or a cell range (e.g. `"B2:"`).
    InvalidChartRange(String),
    /// The XLS writer refused the workbook (a limit of BIFF8 or a compound-file error).
    Xls(String),
    /// A print area that is not `A1:B2` (one range, two cell references, no `$`, ordered).
    InvalidPrintArea(String),
    /// A `WithPageBreaks` row that Excel cannot hold (must be at most 1048576, the last row).
    InvalidPageBreak(usize),
    /// The ODS package could not be written (zip error).
    Ods(String),
    /// A column width that Excel cannot show (must be finite and greater than 0).
    InvalidColumnWidth(f64),
    /// A `WithStyles` key that is not a cell, a range or a row number.
    InvalidStyleRange(String),
    Csv(csv::Error),
    Xlsx(XlsxIoError),
    Io(std::io::Error),
}

impl From<csv::Error> for ExportError {
    fn from(e: csv::Error) -> Self {
        ExportError::Csv(e)
    }
}

impl From<XlsxIoError> for ExportError {
    fn from(e: XlsxIoError) -> Self {
        ExportError::Xlsx(e)
    }
}

impl From<std::io::Error> for ExportError {
    fn from(e: std::io::Error) -> Self {
        ExportError::Io(e)
    }
}

/// A sheet to export. Default methods match a plain `FromArray` export with no concerns.
pub trait Export {
    /// `WithHeadings`: header row. Conflicts with `columns()`.
    fn headings(&self) -> Option<Vec<String>> {
        None
    }

    /// Data rows, positional (index 0 = column A). `FromArray`/`FromCollection`.
    fn rows(&self) -> Vec<Vec<Value>>;

    /// `WithMapping` is implemented when this returns true. Conflicts with `columns()`.
    fn has_mapping(&self) -> bool {
        false
    }

    /// `WithMapping::map()`: applied to each row before writing.
    fn map(&self, row: Vec<Value>) -> Vec<Value> {
        row
    }

    /// `WithColumns`: typed columns. Their titles become the heading row, and each
    /// value is converted with `Column::to_excel`. Values are read by position, not by
    /// attribute name (see PORTING-RUST.md, known deviations).
    fn columns(&self) -> Option<Vec<Column>> {
        None
    }

    /// `WithCustomStartCell`: 1-based (row, column) of the top-left cell. Default A1.
    fn start_cell(&self) -> (usize, usize) {
        (1, 1)
    }

    /// `WithTitle`: sheet title. Default `Worksheet`, as in PhpSpreadsheet.
    fn title(&self) -> Option<String> {
        None
    }

    /// `config/excel.php` csv block: delimiter, enclosure, BOM. CSV only.
    fn csv_options(&self) -> crate::csv_io::CsvOptions {
        crate::csv_io::CsvOptions::default()
    }

    /// `WithColumnFormatting`: (column spec, number format). The spec is a PHP column key:
    /// `"B"` for one column or `"B:D"` for a range. XLSX only.
    fn column_formats(&self) -> Vec<(String, String)> {
        Vec::new()
    }

    /// `WithColumnWidths`: (column spec, width). Same spec syntax as `column_formats`. XLSX only.
    fn column_widths(&self) -> Vec<(String, f64)> {
        Vec::new()
    }

    /// `WithFreezePane`: a cell such as `"A2"` (`freezePane('A2')` in PHP) that starts the
    /// scrolling region. `"A2"` freezes the heading row. XLSX only.
    fn freeze_pane(&self) -> Option<String> {
        None
    }

    /// `WithStyles`: `(range, style)` pairs, in order. A range is `"A1"`, `"A1:B2"` or a row number.
    fn styles(&self) -> Vec<(String, crate::style::CellStyle)> {
        Vec::new()
    }

    /// `WithDrawings`: images on the sheet (XLSX only).
    fn drawings(&self) -> Vec<crate::drawing::Drawing> {
        Vec::new()
    }

    /// `WithStrictNullComparison`: when false (the default), a value written without `WithColumns` is
    /// skipped when it equals null loosely (`$value != null` in Laravel's `Sheet::append`), so `0`, `false`
    /// and `""` leave the cell empty. `WithColumns` writes every value.
    fn strict_null_comparison(&self) -> bool {
        false
    }

    /// `WithCharts`: charts on the sheet (XLSX only).
    fn charts(&self) -> Vec<crate::chart::Chart> {
        Vec::new()
    }

    /// `WithSheetProtection`: `Some(password)` protects the sheet, `Some(None)` without a password
    /// (`sheetProtection()` returns null). `None` when the concern is not implemented.
    fn sheet_protection(&self) -> Option<Option<String>> {
        None
    }

    /// `WithPageBreaks`: rows that get a break, as PHP's `setBreak('A' . $row)`.
    fn page_breaks(&self) -> Vec<usize> {
        Vec::new()
    }

    /// `WithPrintArea`: one range such as `"A1:C10"` (`setPrintArea`).
    fn print_area(&self) -> Option<String> {
        None
    }
}

/// `A1:C10` to `(first_row, first_col, last_row, last_col)`, 1-based. PhpSpreadsheet rejects `$`
/// (absolute) and whitespace, and this port also requires the first corner to be the top-left one,
/// since rust_xlsxwriter cannot hold a reversed range. Other forms are not supported.
pub fn parse_print_area(area: &str) -> Option<(usize, usize, usize, usize)> {
    if area.contains('$') || area.chars().any(char::is_whitespace) {
        return None;
    }
    let (first, last) = area.split_once(':')?;
    let (r1, c1) = crate::column_ref::parse_cell(first)?;
    let (r2, c2) = crate::column_ref::parse_cell(last)?;
    if r1 > r2 || c1 > c2 {
        return None;
    }
    Some((r1, c1, r2, c2))
}

/// The settings a sheet applies on close (`Sheet::close`): protection, page breaks and print area.
/// Validated for every format, as PHP's `close()` runs for CSV too.
type SheetSettings = (Option<Option<String>>, Vec<usize>, Option<(usize, usize, usize, usize)>);

fn sheet_settings(sheet: &dyn Export) -> Result<SheetSettings, ExportError> {
    let print_area = match sheet.print_area() {
        Some(area) => Some(parse_print_area(&area).ok_or_else(|| ExportError::InvalidPrintArea(area.clone()))?),
        None => None,
    };
    let page_breaks = sheet.page_breaks();
    // Excel's last row is 1048576; PhpSpreadsheet rejects anything above it when it saves.
    if let Some(row) = page_breaks.iter().find(|r| **r > 1_048_576) {
        return Err(ExportError::InvalidPageBreak(*row));
    }
    Ok((sheet.sheet_protection(), page_breaks, print_area))
}

/// Builds the full sheet grid (`grid[0]` = worksheet row 1), applying concerns in
/// the same order as `Sheet::open` and `Sheet::appendRows`.
pub fn build_grid(export: &dyn Export) -> Result<Vec<Vec<Value>>, ExportError> {
    build_sheet(export).map(|parts| parts.grid)
}

/// A sheet ready to write: the grid, and the cells that carry links or rich text (positions are absolute).
pub struct SheetParts {
    pub grid: Vec<Vec<Value>>,
    pub links: Vec<xlsx_io::CellLink>,
    pub rich: Vec<xlsx_io::CellRich>,
    pub comments: Vec<xlsx_io::CellComment>,
}

pub fn build_sheet(export: &dyn Export) -> Result<SheetParts, ExportError> {
    let columns = export.columns();
    // Validate the start cell first, so the link positions below are known.
    let (start_row, start_col) = export.start_cell();
    // The sheet ends at XFD1048576; a start cell or a row that runs past it is an error, not a wrap.
    const MAX_ROW: usize = 1_048_576;
    const MAX_COL: usize = 16_384;
    if start_row == 0 || start_col == 0 || start_row > MAX_ROW || start_col > MAX_COL {
        return Err(ExportError::InvalidStartCell(start_row, start_col));
    }

    if columns.is_some() {
        if export.headings().is_some() {
            return Err(ExportError::ConcernConflict(
                "Cannot use WithColumns and WithHeadings on the same sheet.",
            ));
        }
        if export.has_mapping() {
            return Err(ExportError::ConcernConflict(
                "Cannot use WithColumns and WithMapping on the same export.",
            ));
        }
    }

    let headings: Option<Vec<String>> = match &columns {
        Some(cols) => Some(cols.iter().map(|c| c.title.clone()).collect()),
        None => export.headings(),
    };

    // Without WithColumns, Laravel's append() writes only values that are not loosely null (see
    // `Export::strict_null_comparison`); the headings go through the same call.
    let loose_nulls = columns.is_none() && !export.strict_null_comparison();
    let keep = |v: Value| if loose_nulls { loosely_null_as_empty(v) } else { v };

    let mut body: Vec<Vec<Value>> = Vec::new();
    let mut links: Vec<xlsx_io::CellLink> = Vec::new();
    let mut rich: Vec<xlsx_io::CellRich> = Vec::new();
    let mut comments: Vec<xlsx_io::CellComment> = Vec::new();
    if let Some(h) = headings {
        body.push(h.into_iter().map(|s| keep(Value::Str(s))).collect());
    }
    for row in export.rows() {
        let body_index = body.len();
        let row = match &columns {
            Some(cols) => {
                let mut out = Vec::with_capacity(cols.len());
                for (i, c) in cols.iter().enumerate() {
                    let raw = row.get(i).unwrap_or(&Value::Null);
                    if let Some((url, tooltip)) = c.hyperlink_for(raw) {
                        links.push(xlsx_io::CellLink {
                            row: start_row + body_index,
                            col: start_col + i,
                            url,
                            tooltip,
                        });
                    }
                    if let Some(runs) = c.rich_runs(raw).filter(|r| !r.is_empty()) {
                        rich.push(xlsx_io::CellRich { row: start_row + body_index, col: start_col + i, runs });
                    }
                    // Commentable::writeComment runs for every data row, whatever the value (even null).
                    if let Some(text) = c.comment.as_deref().filter(|t| !t.is_empty()) {
                        comments.push(xlsx_io::CellComment {
                            row: start_row + body_index,
                            col: start_col + i,
                            text: text.to_string(),
                            author: c.comment_author.clone(),
                        });
                    }
                    out.push(c.to_excel(raw));
                }
                out
            }
            None => export.map(row).into_iter().map(keep).collect(),
        };
        body.push(row);
    }

    // Apply WithCustomStartCell: pad with empty rows above and empty cells on the left.
    let widest = body.iter().map(Vec::len).max().unwrap_or(0);
    if start_col - 1 + widest > MAX_COL || start_row - 1 + body.len() > MAX_ROW {
        return Err(ExportError::InvalidStartCell(start_row, start_col));
    }
    let mut grid: Vec<Vec<Value>> = vec![Vec::new(); start_row.saturating_sub(1)];
    for row in body {
        let mut padded = vec![Value::Null; start_col.saturating_sub(1)];
        padded.extend(row.into_iter().map(binder_int));
        grid.push(padded);
    }
    Ok(SheetParts { grid, links, rich, comments })
}

/// PhpSpreadsheet's `DefaultValueBinder` gives an integer above 999999999999999 (in absolute value) the string
/// type, so every digit is kept as text. A number cell would round it to a double (PORTING-RUST.md §55).
fn binder_int(value: Value) -> Value {
    match value {
        Value::Int(i) if i.unsigned_abs() > 999_999_999_999_999 => Value::Str(i.to_string()),
        other => other,
    }
}

/// The value Laravel leaves out of a sheet written without strict null comparison: `null`, `0` (and `-0.0`),
/// `false`, and the empty string. It becomes an empty cell. Other values, including `"0"`, are kept.
fn loosely_null_as_empty(value: Value) -> Value {
    match &value {
        Value::Null => value,
        Value::Int(0) | Value::Bool(false) => Value::Null,
        Value::Float(f) if *f == 0.0 => Value::Null,
        Value::Str(s) if s.is_empty() => Value::Null,
        _ => value,
    }
}

/// Exports one sheet and returns the file bytes.
pub fn export_bytes(export: &dyn Export, format: Format) -> Result<Vec<u8>, ExportError> {
    export_workbook(&[export], format)
}

/// Exports several sheets (`WithMultipleSheets`). XLSX holds all of them; CSV can only hold
/// one sheet, so only the first is written (PhpSpreadsheet's CSV writer does the same: it
/// writes the active sheet; this is unverified without the vendor tree).
pub fn export_workbook(sheets: &[&dyn Export], format: Format) -> Result<Vec<u8>, ExportError> {
    export_workbook_with_events(sheets, format, &mut |_| {})
}

/// Lifecycle events of an export, in the order PhpSpreadsheet-based Laravel-Excel raises them
/// (`BeforeExport`, `BeforeSheet`/`AfterSheet` per sheet, then `BeforeWriting`). The sheet index
/// is the position in the `sheets` slice. There is no `AfterExport`: PHP does not raise one.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ExportEvent {
    BeforeExport,
    BeforeSheet(usize),
    AfterSheet(usize),
    BeforeWriting,
}

/// Like `export_workbook`, reporting each lifecycle event to `on_event`.
pub fn export_workbook_with_events(
    sheets: &[&dyn Export],
    format: Format,
    on_event: &mut dyn FnMut(ExportEvent),
) -> Result<Vec<u8>, ExportError> {
    on_event(ExportEvent::BeforeExport);
    match format {
        Format::Csv => {
            // CSV carries no formats, widths or freeze panes, so their settings are not read.
            // Only the first sheet is written, but every sheet raises its events (as in PHP).
            let mut first = Vec::new();
            for (i, sheet) in sheets.iter().enumerate() {
                on_event(ExportEvent::BeforeSheet(i));
                sheet_settings(*sheet)?;
                if i == 0 {
                    first = build_grid(*sheet)?;
                }
                on_event(ExportEvent::AfterSheet(i));
            }
            on_event(ExportEvent::BeforeWriting);
            write_grid_csv(&first, sheets.first().map(|s| s.csv_options()).unwrap_or_default())
        }
        Format::Ods => {
            // Values only, as for HTML; every sheet is written with its title.
            let mut grids: Vec<Vec<Vec<Value>>> = Vec::new();
            let mut titles: Vec<String> = Vec::new();
            for (i, sheet) in sheets.iter().enumerate() {
                on_event(ExportEvent::BeforeSheet(i));
                sheet_settings(*sheet)?;
                titles.push(sheet.title().unwrap_or_default());
                grids.push(build_grid(*sheet)?);
                on_event(ExportEvent::AfterSheet(i));
            }
            let names = crate::xlsx_io::sheet_names(&titles);
            let sheets_out: Vec<(String, Vec<Vec<Value>>)> = names.into_iter().zip(grids).collect();
            on_event(ExportEvent::BeforeWriting);
            crate::ods_export::write_ods(&sheets_out).map_err(|e| ExportError::Ods(format!("{e:?}")))
        }
        Format::Xls => {
            // Values and column widths, as PhpSpreadsheet's Xls writer writes them for these settings.
            let mut xls_sheets = Vec::new();
            for (i, sheet) in sheets.iter().enumerate() {
                on_event(ExportEvent::BeforeSheet(i));
                let (protection, page_breaks, print_area) = sheet_settings(*sheet)?;
                let mut column_widths = Vec::new();
                for (spec, width) in sheet.column_widths() {
                    if !(width.is_finite() && width > 0.0) {
                        return Err(ExportError::InvalidColumnWidth(width));
                    }
                    for col in expand(&spec)? {
                        column_widths.push((col, width));
                    }
                }
                let freeze = match sheet.freeze_pane() {
                    Some(cell) => Some(
                        crate::column_ref::parse_cell(&cell)
                            .ok_or_else(|| ExportError::InvalidFreezePane(cell.clone()))?,
                    ),
                    None => None,
                };
                let mut column_formats = Vec::new();
                for (spec, code) in sheet.column_formats() {
                    for col in expand(&spec)? {
                        column_formats.push((col, code.clone()));
                    }
                }
                let mut styles = Vec::new();
                for (spec, style) in sheet.styles() {
                    let range = crate::style::parse_range(&spec)
                        .ok_or_else(|| ExportError::InvalidStyleRange(spec.clone()))?;
                    styles.push((range, style));
                }
                let parts = build_sheet(*sheet)?;
                let cell_styles = crate::xlsx_io::cell_styles_of(&parts.grid, &styles);
                let pictures = xls_pictures(sheet.drawings(), &column_widths)?;
                xls_sheets.push(crate::xls_export::XlsSheet {
                    title: sheet.title().unwrap_or_default(),
                    grid: parts.grid,
                    column_widths,
                    links: parts.links,
                    freeze,
                    cell_styles,
                    column_formats,
                    protection,
                    page_breaks,
                    print_area,
                    pictures,
                });
                on_event(ExportEvent::AfterSheet(i));
            }
            // Titles are cleaned as for XLSX and ODS, so the names match in every format.
            let titles: Vec<String> = xls_sheets.iter().map(|s| s.title.clone()).collect();
            for (sheet, name) in xls_sheets.iter_mut().zip(crate::xlsx_io::sheet_names(&titles)) {
                sheet.title = name;
            }
            on_event(ExportEvent::BeforeWriting);
            crate::xls_export::write_xls(&xls_sheets).map_err(ExportError::Xls)
        }
        Format::Html => {
            // Every sheet is written, as PhpSpreadsheet's Html writer does with writeAllSheets for
            // WithMultipleSheets. Formats, widths, links, rich text and comments are not written.
            let mut sheets_out: Vec<(String, Vec<Vec<Value>>)> = Vec::new();
            for (i, sheet) in sheets.iter().enumerate() {
                on_event(ExportEvent::BeforeSheet(i));
                sheet_settings(*sheet)?;
                sheets_out.push((sheet.title().unwrap_or_else(|| "Worksheet".to_string()), build_grid(*sheet)?));
                on_event(ExportEvent::AfterSheet(i));
            }
            on_event(ExportEvent::BeforeWriting);
            // The sheet list is written only for several sheets (see `html_export::write_html`).
            Ok(crate::html_export::write_html(&sheets_out, sheets.len() > 1).into_bytes())
        }
        Format::Pdf => {
            // The same HTML as `Format::Html`. PhpSpreadsheet's dompdf writer uses the sheet's paper size,
            // which defaults to Letter (PageSetup::getPaperSizeDefault), in portrait.
            let mut sheets_out: Vec<(String, Vec<Vec<Value>>)> = Vec::new();
            for (i, sheet) in sheets.iter().enumerate() {
                on_event(ExportEvent::BeforeSheet(i));
                sheet_settings(*sheet)?;
                sheets_out.push((sheet.title().unwrap_or_else(|| "Worksheet".to_string()), build_grid(*sheet)?));
                on_event(ExportEvent::AfterSheet(i));
            }
            on_event(ExportEvent::BeforeWriting);
            let html = crate::html_export::write_pdf_html(&sheets_out, sheets.len() > 1);
            Ok(html2pdf_rs::render_html_bytes_with_options(
                html.as_bytes(),
                std::path::Path::new("."),
                &html2pdf_rs::Options::paper("letter").unwrap_or_default(),
            ))
        }
        Format::Xlsx => {
            let mut specs: Vec<xlsx_io::SheetSpec> = Vec::new();
            for (i, sheet) in sheets.iter().enumerate() {
                on_event(ExportEvent::BeforeSheet(i));
                let mut column_formats = Vec::new();
                for (spec, code) in sheet.column_formats() {
                    for col in expand(&spec)? {
                        column_formats.push((col, code.clone()));
                    }
                }
                let mut column_widths = Vec::new();
                for (spec, width) in sheet.column_widths() {
                    if !(width.is_finite() && width > 0.0) {
                        return Err(ExportError::InvalidColumnWidth(width));
                    }
                    for col in expand(&spec)? {
                        column_widths.push((col, width));
                    }
                }
                let freeze = match sheet.freeze_pane() {
                    Some(cell) => Some(
                        crate::column_ref::parse_cell(&cell)
                            .ok_or_else(|| ExportError::InvalidFreezePane(cell.clone()))?,
                    ),
                    None => None,
                };
                let mut styles = Vec::new();
                for (spec, style) in sheet.styles() {
                    let range = crate::style::parse_range(&spec)
                        .ok_or_else(|| ExportError::InvalidStyleRange(spec.clone()))?;
                    styles.push((range, style));
                }
                let (protection, page_breaks, print_area) = sheet_settings(*sheet)?;
                let parts = build_sheet(*sheet)?;
                let charts = sheet.charts().iter().map(crate::chart::resolve).collect::<Result<Vec<_>, _>>()?;
                let mut drawings = Vec::new();
                for d in sheet.drawings() {
                    let (row, col) = crate::column_ref::parse_cell(&d.coordinates)
                        .ok_or_else(|| ExportError::InvalidDrawingCoordinates(d.coordinates.clone()))?;
                    if !std::path::Path::new(&d.path).is_file() {
                        return Err(ExportError::DrawingFileNotFound(d.path.clone()));
                    }
                    drawings.push(xlsx_io::DrawingSpec {
                        row,
                        col,
                        path: d.path,
                        offset_x: d.offset_x,
                        offset_y: d.offset_y,
                        width: d.width,
                        height: d.height,
                    });
                }
                specs.push(xlsx_io::SheetSpec {
                    drawings,
                    charts,
                    protection,
                    page_breaks,
                    print_area,
                    title: sheet.title().unwrap_or_else(|| "Worksheet".to_string()),
                    grid: parts.grid,
                    column_formats,
                    column_widths,
                    freeze,
                    styles,
                    links: parts.links,
                    rich: parts.rich,
                    comments: parts.comments,
                });
                on_event(ExportEvent::AfterSheet(i));
            }
            on_event(ExportEvent::BeforeWriting);
            Ok(xlsx_io::write_sheet_specs(&specs)?)
        }
    }
}

fn expand(spec: &str) -> Result<Vec<usize>, ExportError> {
    crate::column_ref::expand_column_spec(spec).ok_or_else(|| ExportError::InvalidColumn(spec.to_string()))
}

fn write_grid_csv(grid: &[Vec<Value>], opts: crate::csv_io::CsvOptions) -> Result<Vec<u8>, ExportError> {
    let mut buf = Vec::new();
    opts.validate()?;
    if opts.use_bom {
        buf.extend_from_slice(crate::csv_io::UTF8_BOM);
    }
    {
        let mut wtr = csv::WriterBuilder::new()
            .flexible(true)
            .delimiter(opts.delimiter)
            .quote(opts.enclosure)
            .terminator(crate::csv_io::terminator(&opts))
            .quote_style(csv::QuoteStyle::Always)
            .from_writer(&mut buf);
        for row in grid {
            let record: Vec<String> = row.iter().map(crate::csv_io::cell_text).collect();
            wtr.write_record(&record)?;
        }
        wtr.flush()?;
    }
    Ok(buf)
}

/// The pictures of an XLS sheet: each file is read and must be PNG or JPEG. Its size is the one the XLSX
/// writer gives it (`xlsx_io::drawing_pixel_size`), and its anchor is PhpSpreadsheet's (`xls_escher::anchor`).
fn xls_pictures(
    drawings: Vec<crate::drawing::Drawing>,
    column_widths: &[(usize, f64)],
) -> Result<Vec<crate::xls_escher::Picture>, ExportError> {
    let widths: std::collections::HashMap<usize, f64> = column_widths.iter().copied().collect();
    let mut out = Vec::with_capacity(drawings.len());
    for d in drawings {
        let (row, col) = crate::column_ref::parse_cell(&d.coordinates)
            .ok_or_else(|| ExportError::InvalidDrawingCoordinates(d.coordinates.clone()))?;
        if !std::path::Path::new(&d.path).is_file() {
            return Err(ExportError::DrawingFileNotFound(d.path.clone()));
        }
        let data = std::fs::read(&d.path).map_err(|_| ExportError::DrawingFileNotFound(d.path.clone()))?;
        let blip = crate::xls_escher::blip_of(&data).ok_or_else(|| ExportError::PictureFormatInXls(d.path.clone()))?;
        let (width, height) = crate::xlsx_io::drawing_pixel_size(&d.path, d.width, d.height)?;
        let anchor = crate::xls_escher::anchor(&widths, (row, col), (d.offset_x, d.offset_y), (width, height))
            .map_err(ExportError::XlsAnchor)?;
        out.push(crate::xls_escher::Picture { blip, data, anchor });
    }
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn integers_above_fifteen_nines_are_text_like_the_value_binder() {
        assert_eq!(binder_int(Value::Int(999_999_999_999_999)), Value::Int(999_999_999_999_999));
        assert_eq!(binder_int(Value::Int(-999_999_999_999_999)), Value::Int(-999_999_999_999_999));
        assert_eq!(binder_int(Value::Int(1_000_000_000_000_000)), Value::Str("1000000000000000".into()));
        assert_eq!(binder_int(Value::Int(i64::MIN)), Value::Str("-9223372036854775808".into()));
        assert_eq!(binder_int(Value::Float(1e20)), Value::Float(1e20));
    }

    #[test]
    fn loosely_null_values_are_left_out_unless_strict() {
        // Recorded from Laravel-Excel 4.x (PHP 8.3), CSV export: 0, false, "", 0.0 and null leave the
        // cell empty; "0" and 1.5 are kept.
        struct Row {
            strict: bool,
        }
        impl Export for Row {
            fn rows(&self) -> Vec<Vec<Value>> {
                vec![vec![
                    Value::Str("zero".into()),
                    Value::Int(0),
                    Value::Str("false".into()),
                    Value::Bool(false),
                    Value::Str("empty".into()),
                    Value::Str(String::new()),
                    Value::Str("zero-string".into()),
                    Value::Str("0".into()),
                    Value::Str("float".into()),
                    Value::Float(0.0),
                    Value::Str("null".into()),
                    Value::Null,
                    Value::Str("half".into()),
                    Value::Float(1.5),
                ]]
            }
            fn strict_null_comparison(&self) -> bool {
                self.strict
            }
        }
        let loose = export_bytes(&Row { strict: false }, Format::Csv).unwrap();
        assert_eq!(
            String::from_utf8(loose).unwrap(),
            "\"zero\",\"\",\"false\",\"\",\"empty\",\"\",\"zero-string\",\"0\",\"float\",\"\",\"null\",\"\",\"half\",\"1.5\"\r\n"
        );
        let strict = export_bytes(&Row { strict: true }, Format::Csv).unwrap();
        // Strict: the integer 0 and the boolean false are written as values.
        // Strict: the integer 0, the boolean false and the float 0.0 are written; false is FALSE, as PhpSpreadsheet writes it.
        assert_eq!(
            String::from_utf8(strict).unwrap(),
            "\"zero\",\"0\",\"false\",\"FALSE\",\"empty\",\"\",\"zero-string\",\"0\",\"float\",\"0\",\"null\",\"\",\"half\",\"1.5\"\r\n"
        );
    }

    #[test]
    fn scatter_and_radar_charts_are_written() {
        use crate::chart::{Chart, ChartKind, ChartSeries};
        struct Two;
        impl Export for Two {
            fn rows(&self) -> Vec<Vec<Value>> {
                vec![vec![Value::Int(1), Value::Int(2)], vec![Value::Int(2), Value::Int(4)]]
            }
            fn charts(&self) -> Vec<Chart> {
                let mut scatter = Chart::new("s", ChartKind::Scatter, "D1");
                scatter.series = vec![ChartSeries { name: None, categories: Some("A1:A2".into()), values: "B1:B2".into() }];
                let mut radar = Chart::new("r", ChartKind::Radar, "D18");
                radar.series = vec![ChartSeries { name: None, categories: Some("A1:A2".into()), values: "B1:B2".into() }];
                vec![scatter, radar]
            }
        }
        let bytes = export_bytes(&Two, Format::Xlsx).unwrap();
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        let mut first = String::new();
        std::io::Read::read_to_string(&mut zip.by_name("xl/charts/chart1.xml").unwrap(), &mut first).unwrap();
        assert!(first.contains("<c:scatterChart>"));
        let mut second = String::new();
        std::io::Read::read_to_string(&mut zip.by_name("xl/charts/chart2.xml").unwrap(), &mut second).unwrap();
        assert!(second.contains("<c:radarChart>"));
    }

    #[test]
    fn charts_are_written_into_the_sheet_package() {
        use crate::chart::{Chart, ChartKind, ChartSeries, LegendPosition};
        struct WithChart;
        impl Export for WithChart {
            fn rows(&self) -> Vec<Vec<Value>> {
                vec![vec![Value::Str("Month".into()), Value::Int(10)], vec![Value::Str("Jan".into()), Value::Int(20)]]
            }
            fn charts(&self) -> Vec<Chart> {
                let mut chart = Chart::new("c1", ChartKind::Column, "D2");
                chart.title = Some("Monthly".into());
                chart.legend = Some(LegendPosition::Bottom);
                chart.series = vec![ChartSeries { name: Some("Sales".into()), categories: Some("A2:A3".into()), values: "B2:B3".into() }];
                vec![chart]
            }
        }
        let bytes = export_bytes(&WithChart, Format::Xlsx).unwrap();
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        let mut xml = String::new();
        std::io::Read::read_to_string(&mut zip.by_name("xl/charts/chart1.xml").unwrap(), &mut xml).unwrap();
        assert!(xml.contains("<c:barChart>"));
        assert!(xml.contains("Monthly"));
        // No title set: the sheet is "Worksheet", as in the export code.
        assert!(xml.contains("Worksheet!$B$2:$B$3"));
    }

    #[test]
    fn invalid_chart_range_is_an_error() {
        use crate::chart::{Chart, ChartKind, ChartSeries};
        struct Bad;
        impl Export for Bad {
            fn rows(&self) -> Vec<Vec<Value>> {
                vec![vec![Value::Int(1)]]
            }
            fn charts(&self) -> Vec<Chart> {
                let mut chart = Chart::new("c1", ChartKind::Line, "D2");
                chart.series = vec![ChartSeries { name: None, categories: None, values: "B:".into() }];
                vec![chart]
            }
        }
        assert!(matches!(export_bytes(&Bad, Format::Xlsx), Err(ExportError::InvalidChartRange(_))));
    }

    #[test]
    fn pdf_export_is_a_pdf_document() {
        struct Two;
        impl Export for Two {
            fn rows(&self) -> Vec<Vec<Value>> {
                vec![vec![Value::Str("Name".into()), Value::Int(3)], vec![Value::Str("Ann".into()), Value::Null]]
            }
        }
        let bytes = export_bytes(&Two, Format::Pdf).unwrap();
        assert!(bytes.starts_with(b"%PDF-"), "not a PDF: {:?}", &bytes[..bytes.len().min(8)]);
        assert!(bytes.windows(5).any(|w| w == b"%%EOF"));
    }
    use crate::column::ColumnKind;
    use crate::xlsx_io::read_xlsx;

    struct People;

    impl Export for People {
        fn headings(&self) -> Option<Vec<String>> {
            Some(vec!["Name".into(), "Qty".into()])
        }
        fn rows(&self) -> Vec<Vec<Value>> {
            vec![vec![Value::Str("Ann".into()), Value::Int(3)]]
        }
    }

    struct Mapped;

    impl Export for Mapped {
        fn rows(&self) -> Vec<Vec<Value>> {
            vec![vec![Value::Str("ann".into())]]
        }
        fn has_mapping(&self) -> bool {
            true
        }
        fn map(&self, row: Vec<Value>) -> Vec<Value> {
            row.into_iter()
                .map(|v| Value::Str(v.to_text().to_uppercase()))
                .collect()
        }
    }

    struct Typed;

    impl Export for Typed {
        fn rows(&self) -> Vec<Vec<Value>> {
            vec![vec![Value::Str("12abc".into())]]
        }
        fn columns(&self) -> Option<Vec<Column>> {
            Some(vec![Column::make("Qty", ColumnKind::Number)])
        }
    }

    struct Conflict;

    impl Export for Conflict {
        fn headings(&self) -> Option<Vec<String>> {
            Some(vec!["x".into()])
        }
        fn rows(&self) -> Vec<Vec<Value>> {
            vec![]
        }
        fn columns(&self) -> Option<Vec<Column>> {
            Some(vec![Column::make("x", ColumnKind::Text)])
        }
    }

    #[test]
    fn headings_then_rows_as_csv() {
        let out = export_bytes(&People, Format::Csv).unwrap();
        let nl = crate::csv_io::platform_eol();
        assert_eq!(String::from_utf8(out).unwrap(), format!("\"Name\",\"Qty\"{nl}\"Ann\",\"3\"{nl}"));
    }

    struct Commented;
    impl Export for Commented {
        fn rows(&self) -> Vec<Vec<Value>> {
            vec![
                vec![Value::Str("Ann".into()), Value::Int(3)],
                vec![Value::Null, Value::Null],
            ]
        }
        fn columns(&self) -> Option<Vec<Column>> {
            Some(vec![
                Column::make("Name", ColumnKind::Text).with_comment("Full name", Some("Writer")),
                Column::make("Qty", ColumnKind::Number).with_comment("", None),
            ])
        }
    }

    #[test]
    fn comments_are_written_for_every_data_cell_including_empty_ones() {
        let parts = build_sheet(&Commented).unwrap();
        // Heading row is not commented; both data rows get the Name note (values may be null);
        // the Qty note has empty text, so it writes nothing.
        let at: Vec<(usize, usize)> = parts.comments.iter().map(|c| (c.row, c.col)).collect();
        assert_eq!(at, vec![(2, 1), (3, 1)]);
        assert_eq!(parts.comments[0].author.as_deref(), Some("Writer"));
        assert_eq!(parts.comments[0].text, "Full name");
    }

    struct Settings(&'static str);
    impl Export for Settings {
        fn rows(&self) -> Vec<Vec<Value>> {
            vec![vec![Value::Int(1)]]
        }
        fn sheet_protection(&self) -> Option<Option<String>> {
            Some(None)
        }
        fn print_area(&self) -> Option<String> {
            Some(self.0.to_string())
        }
    }

    #[test]
    fn print_area_parses_one_range_and_rejects_others() {
        assert_eq!(parse_print_area("B2:C3"), Some((2, 2, 3, 3)));
        assert_eq!(parse_print_area("A1"), None);
        assert_eq!(parse_print_area("A1:B2,C1:D2"), None);
        assert_eq!(parse_print_area("$A$1:$B$2"), None);
        assert_eq!(parse_print_area(" A1:B2"), None);
        assert_eq!(parse_print_area("B4:A1"), None);
        let err = export_bytes(&Settings("A1:B2,C1:D2"), Format::Xlsx).unwrap_err();
        assert!(matches!(err, ExportError::InvalidPrintArea(_)));
    }

    struct BadBreak;
    impl Export for BadBreak {
        fn rows(&self) -> Vec<Vec<Value>> {
            vec![vec![Value::Int(1)]]
        }
        fn page_breaks(&self) -> Vec<usize> {
            vec![1_048_577]
        }
    }

    #[test]
    fn invalid_settings_are_rejected_for_every_format_like_phpspreadsheet_close() {
        let err = export_bytes(&BadBreak, Format::Xlsx).unwrap_err();
        assert!(matches!(err, ExportError::InvalidPageBreak(1_048_577)));
        let err = export_bytes(&BadBreak, Format::Csv).unwrap_err();
        assert!(matches!(err, ExportError::InvalidPageBreak(1_048_577)));
        let err = export_bytes(&Settings("$A$1:$B$2"), Format::Csv).unwrap_err();
        assert!(matches!(err, ExportError::InvalidPrintArea(_)));
    }

    #[test]
    fn protection_writes_sheet_only_as_phpspreadsheet_does() {
        let bytes = export_bytes(&Settings("A1:B2"), Format::Xlsx).unwrap();
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        let mut xml = String::new();
        std::io::Read::read_to_string(&mut zip.by_name("xl/worksheets/sheet1.xml").unwrap(), &mut xml).unwrap();
        assert!(xml.contains("<sheetProtection"), "{xml}");
        assert!(!xml.contains("objects=\"1\""), "objects must not be locked: {xml}");
        assert!(!xml.contains("scenarios=\"1\""), "scenarios must not be locked: {xml}");
    }

    #[test]
    fn mapping_is_applied() {
        let grid = build_grid(&Mapped).unwrap();
        assert_eq!(grid, vec![vec![Value::Str("ANN".into())]]);
    }

    #[test]
    fn columns_title_headings_and_cast_values() {
        let grid = build_grid(&Typed).unwrap();
        assert_eq!(grid[0], vec![Value::Str("Qty".into())]);
        assert_eq!(grid[1], vec![Value::Int(12)]);
    }

    #[test]
    fn columns_with_headings_is_a_conflict() {
        assert!(matches!(
            build_grid(&Conflict),
            Err(ExportError::ConcernConflict(_))
        ));
    }

    struct Offset;

    impl Export for Offset {
        fn headings(&self) -> Option<Vec<String>> {
            Some(vec!["H".into()])
        }
        fn rows(&self) -> Vec<Vec<Value>> {
            vec![vec![Value::Int(7)]]
        }
        fn start_cell(&self) -> (usize, usize) {
            (3, 2)
        }
    }

    struct ZeroStart;

    impl Export for ZeroStart {
        fn rows(&self) -> Vec<Vec<Value>> {
            vec![]
        }
        fn start_cell(&self) -> (usize, usize) {
            (0, 0)
        }
    }

    #[test]
    fn zero_start_cell_is_an_error() {
        assert!(matches!(
            build_grid(&ZeroStart),
            Err(ExportError::InvalidStartCell(0, 0))
        ));
    }

    struct SemiCsv;
    impl Export for SemiCsv {
        fn rows(&self) -> Vec<Vec<Value>> {
            vec![vec![Value::Str("a;b".into()), Value::Int(2)]]
        }
        fn csv_options(&self) -> crate::csv_io::CsvOptions {
            crate::csv_io::CsvOptions {
                delimiter: b';',
                enclosure: b'"',
                use_bom: true,
                auto_detect: false,
                ..Default::default()
            }
        }
    }

    #[test]
    fn csv_export_honours_delimiter_and_bom() {
        let bytes = export_bytes(&SemiCsv, Format::Csv).unwrap();
        assert_eq!(&bytes[..3], &[0xEF, 0xBB, 0xBF]);
        let nl = crate::csv_io::platform_eol();
        assert_eq!(String::from_utf8(bytes[3..].to_vec()).unwrap(), format!("\"a;b\";\"2\"{nl}"));
    }

    struct Lines;
    impl Export for Lines {
        fn rows(&self) -> Vec<Vec<Value>> {
            vec![vec![Value::Str("a".into()), Value::Int(1)], vec![Value::Str("b".into()), Value::Int(2)]]
        }
    }

    fn record_events(sheets: &[&dyn Export], format: Format) -> Vec<ExportEvent> {
        let mut seen = Vec::new();
        export_workbook_with_events(sheets, format, &mut |e| seen.push(e)).unwrap();
        seen
    }

    #[test]
    fn export_events_match_laravel_order() {
        // Sequences recorded from Laravel-Excel 4.x (PHP 8.3, phpspreadsheet 5.13.0) by WithEvents listeners.
        use ExportEvent::*;
        let single = record_events(&[&Lines], Format::Xlsx);
        assert_eq!(single, vec![BeforeExport, BeforeSheet(0), AfterSheet(0), BeforeWriting]);

        let multi = record_events(&[&Lines, &Lines], Format::Xlsx);
        assert_eq!(multi, vec![BeforeExport, BeforeSheet(0), AfterSheet(0), BeforeSheet(1), AfterSheet(1), BeforeWriting]);

        // CSV writes only the first sheet, but every sheet still raises its events, as in PHP.
        let csv = record_events(&[&Lines, &Lines], Format::Csv);
        assert_eq!(csv, multi);
    }

    #[test]
    fn csv_bytes_match_phpspreadsheet_writer() {
        // Byte-for-byte output of PhpSpreadsheet's Writer\Csv for this grid (phpspreadsheet 5.13.0).
        let grid = vec![
            vec![Value::Str("Name".into()), Value::Str("Note".into()), Value::Str("Multi".into()), Value::Str("Qty".into())],
            vec![Value::Str("Ann".into()), Value::Str("plain".into()), Value::Str("a\nb".into()), Value::Int(3)],
            vec![Value::Str("Bob".into()), Value::Str("".into()), Value::Str("x\"y".into()), Value::Float(2.5)],
        ];
        let bytes = write_grid_csv(&grid, crate::csv_io::CsvOptions::default()).unwrap();
        assert_eq!(
            String::from_utf8(bytes).unwrap(),
            // The embedded "a\nb" keeps its LF; only row terminators follow the platform.
            format!(
                "\"Name\",\"Note\",\"Multi\",\"Qty\"{nl}\"Ann\",\"plain\",\"a\nb\",\"3\"{nl}\"Bob\",\"\",\"x\"\"y\",\"2.5\"{nl}",
                nl = crate::csv_io::platform_eol()
            )
        );
    }

    struct BadSpecs {
        width: f64,
        format_spec: &'static str,
    }
    impl Export for BadSpecs {
        fn rows(&self) -> Vec<Vec<Value>> {
            vec![vec![Value::Int(1)]]
        }
        fn column_formats(&self) -> Vec<(String, String)> {
            vec![(self.format_spec.into(), "0".into())]
        }
        fn column_widths(&self) -> Vec<(String, f64)> {
            vec![("A".into(), self.width)]
        }
        fn freeze_pane(&self) -> Option<String> {
            Some("$A$2".into())
        }
    }

    #[test]
    fn csv_ignores_xlsx_only_settings_and_xlsx_rejects_bad_width() {
        // CSV never reads formats, widths or freeze panes, so bad values there are not errors.
        let bad_all = BadSpecs { width: 0.0, format_spec: "AAAA" };
        assert!(export_bytes(&bad_all, Format::Csv).is_ok());
        // XLSX: a bad width is reported (format spec here is valid).
        let bad_width = BadSpecs { width: 0.0, format_spec: "A" };
        assert!(matches!(
            export_bytes(&bad_width, Format::Xlsx),
            Err(ExportError::InvalidColumnWidth(_))
        ));
        // XLSX: a bad format spec is reported.
        assert!(matches!(
            export_bytes(&bad_all, Format::Xlsx),
            Err(ExportError::InvalidColumn(_))
        ));
    }

    #[test]
    fn whole_sheet_format_range_is_fast_and_ok() {
        struct Whole;
        impl Export for Whole {
            fn rows(&self) -> Vec<Vec<Value>> {
                vec![vec![Value::Float(1.5)]; 50]
            }
            fn column_formats(&self) -> Vec<(String, String)> {
                vec![("A:XFD".into(), "0.00".into())]
            }
        }
        let bytes = export_bytes(&Whole, Format::Xlsx).unwrap();
        assert_eq!(read_xlsx(&bytes).unwrap()[49][0], Value::Float(1.5));
    }

    struct Styled;

    impl Export for Styled {
        fn headings(&self) -> Option<Vec<String>> {
            Some(vec!["Amount".into()])
        }
        fn rows(&self) -> Vec<Vec<Value>> {
            vec![vec![Value::Float(99.5)]]
        }
        fn column_formats(&self) -> Vec<(String, String)> {
            vec![("A".into(), "0.00".into())]
        }
        fn column_widths(&self) -> Vec<(String, f64)> {
            vec![("A:A".into(), 18.0)]
        }
        fn freeze_pane(&self) -> Option<String> {
            Some("A2".into())
        }
    }

    #[test]
    fn styled_export_keeps_values_and_is_xlsx() {
        let bytes = export_bytes(&Styled, Format::Xlsx).unwrap();
        let grid = read_xlsx(&bytes).unwrap();
        assert_eq!(grid[1][0], Value::Float(99.5));
    }

    #[test]
    fn custom_start_cell_offsets_xlsx() {
        let bytes = export_bytes(&Offset, Format::Xlsx).unwrap();
        let grid = read_xlsx(&bytes).unwrap();
        // Heading lands on B3, data on B4 (1-based).
        assert_eq!(grid[2][1], Value::Str("H".into()));
        assert_eq!(grid[3][1], Value::Int(7));
    }
}
