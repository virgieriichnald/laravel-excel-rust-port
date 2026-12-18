use crate::style::{CellStyle, StyleRange};
use crate::value::Value;
use calamine::{open_workbook_from_rs, Data, Range, Reader, Xls, Xlsx};
use crate::rich_text::RichRun;
use rust_xlsxwriter::{
    Chart, ChartLegendPosition, ChartRange, ChartType, Color, Format, FormatScript, FormatUnderline, Image, Note,
    ProtectionOptions, Workbook, XlsxError,
};
use std::borrow::Cow;
use std::collections::{BTreeMap, HashMap};
use std::io::Cursor;

/// Errors from XLSX reading or writing.
#[derive(Debug)]
pub enum XlsxIoError {
    Write(XlsxError),
    Read(String),
}

impl From<XlsxError> for XlsxIoError {
    fn from(e: XlsxError) -> Self {
        XlsxIoError::Write(e)
    }
}

/// Everything needed to write one sheet. Column numbers are 1-based (A = 1), as in the PHP concerns.
#[derive(Debug, Clone, Default)]
pub struct SheetSpec {
    pub title: String,
    /// `grid[0]` is worksheet row 1; `Value::Null` cells are left empty.
    pub grid: Vec<Vec<Value>>,
    /// `WithColumnFormatting`: number format per column, applied to numeric cells.
    pub column_formats: Vec<(usize, String)>,
    /// `WithColumnWidths`: width per column.
    pub column_widths: Vec<(usize, f64)>,
    /// `WithFreezePane`: 1-based (row, column) of the top-left cell of the scrolling region.
    pub freeze: Option<(usize, usize)>,
    /// `WithStyles`: cell, range or row styles, applied in order.
    pub styles: Vec<(StyleRange, CellStyle)>,
    /// `WithSheetProtection`: `Some(password)` protects; `Some(None)` protects without a password.
    pub protection: Option<Option<String>>,
    /// `WithPageBreaks`: rows (1-based) that get a page break.
    pub page_breaks: Vec<usize>,
    /// `WithPrintArea`: (first row, first col, last row, last col), 1-based.
    pub print_area: Option<(usize, usize, usize, usize)>,
    /// `Hyperlink` columns: a link on each cell, written after the values (text = the cell's value).
    pub links: Vec<CellLink>,
    /// `RichText` columns: formatted runs for a cell, written over its plain value.
    pub rich: Vec<CellRich>,
    /// `Commentable` columns: a note on each cell.
    pub comments: Vec<CellComment>,
    /// `WithDrawings`: images on the sheet.
    pub drawings: Vec<DrawingSpec>,
    /// `WithCharts`: charts on the sheet; their ranges are on this sheet.
    pub charts: Vec<crate::chart::ResolvedChart>,
}

/// An image anchored to a cell (1-based row and column), with its offset and size in pixels.
#[derive(Debug, Clone, PartialEq)]
pub struct DrawingSpec {
    pub row: usize,
    pub col: usize,
    pub path: String,
    pub offset_x: u32,
    pub offset_y: u32,
    pub width: Option<u32>,
    pub height: Option<u32>,
}

/// A cell note (1-based row and column). The author defaults to `Author`, as in PhpSpreadsheet.
#[derive(Debug, Clone, PartialEq)]
pub struct CellComment {
    pub row: usize,
    pub col: usize,
    pub text: String,
    pub author: Option<String>,
}

/// Rich text runs for one cell (1-based row and column).
#[derive(Debug, Clone, PartialEq)]
pub struct CellRich {
    pub row: usize,
    pub col: usize,
    pub runs: Vec<RichRun>,
}

/// The cell format of one rich text run (PhpSpreadsheet `Font` of a `Run`).
fn run_format(run: &RichRun) -> Format {
    let mut f = Format::new();
    if run.bold {
        f = f.set_bold();
    }
    if run.italic {
        f = f.set_italic();
    }
    if run.underline {
        f = f.set_underline(FormatUnderline::Single);
    }
    if run.strikethrough {
        f = f.set_font_strikethrough();
    }
    if run.superscript {
        f = f.set_font_script(FormatScript::Superscript);
    }
    if run.subscript {
        f = f.set_font_script(FormatScript::Subscript);
    }
    // PhpSpreadsheet writes an explicit run font for every run (colour, size and name), defaults
    // included, and reads a run without one as plain text. Write the defaults too, so both match.
    f = f.set_font_color(Color::RGB(run.color.unwrap_or(0x000000)));
    f = f.set_font_size(run.size.unwrap_or(11.0));
    f = f.set_font_name(run.name.as_deref().unwrap_or("Calibri"));
    f
}

/// A hyperlink on one cell (1-based row and column, as in `StyleRange`).
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CellLink {
    pub row: usize,
    pub col: usize,
    pub url: String,
    pub tooltip: String,
}

/// Links by `(row, col)` (1-based) to `(url, tooltip)`, for import.
pub type LinkMap = HashMap<(usize, usize), (String, String)>;

/// `CellLink`s as a `LinkMap`.
pub fn link_map(links: &[CellLink]) -> LinkMap {
    links
        .iter()
        .map(|l| ((l.row, l.col), (l.url.clone(), l.tooltip.clone())))
        .collect()
}

/// Mirrors `Sheet::open` title cleaning: strip `*:/\?[]`, cut to 31 UTF-16 units,
/// and strip leading/trailing apostrophes (the writer rejects them; PHP does not, see PORTING-RUST.md).
pub fn clean_sheet_title(title: &str) -> String {
    let stripped: String = title.chars().filter(|c| !"*:/\\?[]".contains(*c)).collect();
    truncate_units(&stripped, 31).trim_matches('\'').to_string()
}

/// The worksheet names for `titles`, in order, as PhpSpreadsheet gives them: cleaned like
/// `Sheet::open`, `Worksheet` when empty, and unique case-insensitively. On a clash the base is cut
/// so that base + suffix still fits in 31 UTF-16 units, then the next suffix is tried.
pub fn sheet_names(titles: &[String]) -> Vec<String> {
    let mut used: Vec<String> = Vec::new();
    let mut out = Vec::new();
    for title in titles {
        let mut base = clean_sheet_title(title);
        if base.is_empty() {
            base = "Worksheet".to_string();
        }
        let mut name = base.clone();
        let mut k = 0;
        while used.iter().any(|u| u.eq_ignore_ascii_case(&name)) {
            k += 1;
            // PhpSpreadsheet adds " 1", " 2", ... with a space (Worksheet::getTitle / Spreadsheet::createSheet).
            let suffix = format!(" {k}");
            name = format!("{}{}", truncate_units(&base, 31 - suffix.len()), suffix);
        }
        used.push(name.clone());
        out.push(name);
    }
    out
}

/// Longest prefix of `s` whose UTF-16 length is at most `max_units`.
fn truncate_units(s: &str, max_units: usize) -> String {
    let mut out = String::new();
    let mut units = 0usize;
    for c in s.chars() {
        let u = c.len_utf16();
        if units + u > max_units {
            break;
        }
        units += u;
        out.push(c);
    }
    out
}

/// Excel's column limit (XFD). 1-based.
const MAX_COLUMN: usize = 16_384;

fn valid_column(col: usize) -> bool {
    (1..=MAX_COLUMN).contains(&col)
}

/// Writes one or more fully specified sheets into an XLSX file and returns its bytes.
/// Empty titles fall back to `Worksheet`; duplicates get a space and a number, `Same 1`, `Same 2`, as PhpSpreadsheet does.
fn chart_type(kind: crate::chart::ChartKind) -> ChartType {
    use crate::chart::ChartKind;
    match kind {
        ChartKind::Column => ChartType::Column,
        ChartKind::ColumnStacked => ChartType::ColumnStacked,
        ChartKind::Bar => ChartType::Bar,
        ChartKind::Line => ChartType::Line,
        ChartKind::Area => ChartType::Area,
        ChartKind::Pie => ChartType::Pie,
        ChartKind::Doughnut => ChartType::Doughnut,
        ChartKind::Scatter => ChartType::Scatter,
        ChartKind::Radar => ChartType::Radar,
    }
}

fn legend_position(position: crate::chart::LegendPosition) -> ChartLegendPosition {
    use crate::chart::LegendPosition;
    match position {
        LegendPosition::Top => ChartLegendPosition::Top,
        LegendPosition::Bottom => ChartLegendPosition::Bottom,
        LegendPosition::Left => ChartLegendPosition::Left,
        LegendPosition::Right => ChartLegendPosition::Right,
        LegendPosition::TopRight => ChartLegendPosition::TopRight,
    }
}

pub fn write_sheet_specs(specs: &[SheetSpec]) -> Result<Vec<u8>, XlsxIoError> {
    let mut workbook = Workbook::new();
    let names = sheet_names(&specs.iter().map(|s| s.title.clone()).collect::<Vec<_>>());

    for (spec, name) in specs.iter().zip(names.iter()) {
        let sheet = workbook.add_worksheet();
        sheet.set_name(name.as_str())?;

        // Column numbers outside Excel's grid (1..=16384) are ignored, so they cannot wrap
        // onto column A. A width that is not positive is ignored: a zero width would hide the column.
        for (col, width) in &spec.column_widths {
            if valid_column(*col) && width.is_finite() && *width > 0.0 {
                sheet.set_column_width((*col - 1) as u16, *width)?;
            }
        }

        // One number format per column, indexed by column (0-based). A later entry for the same
        // column replaces an earlier one, as in PHP where the last formatColumn call wins.
        let mut column_code: Vec<Option<String>> = vec![None; MAX_COLUMN];
        for (col, code) in &spec.column_formats {
            if valid_column(*col) {
                column_code[*col - 1] = Some(code.clone());
            }
        }

        // PHP formatColumn styles B1:B{highestRow}, empty cells included. Styling every
        // empty cell of a whole-sheet range (A:XFD) would write hundreds of millions of blank
        // cells, so empty cells are styled only up to the widest data row (deviation, see PORTING-RUST.md).
        let highest_row = spec.grid.len();
        let data_width = spec.grid.iter().map(|r| r.len()).max().unwrap_or(0);
        let cell_styles = cell_styles_of(&spec.grid, &spec.styles);

        // The format of one cell (0-based): the column's number format, with the cell's style on top,
        // because a style attribute overrides the column format where both apply.
        // The column formats are built once; only styled cells build their own format.
        let column_format: Vec<Option<Format>> = column_code
            .iter()
            .map(|code| code.as_ref().map(|c| Format::new().set_num_format(c.as_str())))
            .collect();
        let format_at = |row0: u32, col0: u16| -> Option<Cow<'_, Format>> {
            let base = column_format.get(col0 as usize).and_then(|f| f.as_ref());
            match cell_styles.get(&(row0 as usize + 1, col0 as usize + 1)) {
                None => base.map(Cow::Borrowed),
                Some(st) => Some(Cow::Owned(st.apply(base.cloned().unwrap_or_else(Format::new)))),
            }
        };

        for (col_idx, code) in column_code.iter().enumerate().take(data_width) {
            if code.is_some() {
                for (r, row) in spec.grid.iter().enumerate().take(highest_row) {
                    let has_value = row.get(col_idx).is_some_and(|v| *v != Value::Null);
                    if !has_value {
                        if let Some(f) = format_at(r as u32, col_idx as u16) {
                            sheet.write_blank(r as u32, col_idx as u16, f.as_ref())?;
                        }
                    }
                }
            }
        }
        // Styled cells without a value, including explicit ranges beyond the data.
        for &(r1, c1) in cell_styles.keys() {
            let (r0, c0) = (r1 - 1, c1 - 1);
            let has_value = spec
                .grid
                .get(r0)
                .and_then(|row| row.get(c0))
                .is_some_and(|v| *v != Value::Null);
            if !has_value {
                if let Some(f) = format_at(r0 as u32, c0 as u16) {
                    sheet.write_blank(r0 as u32, c0 as u16, f.as_ref())?;
                }
            }
        }

        for (r, row) in spec.grid.iter().enumerate() {
            for (c, v) in row.iter().enumerate() {
                let (r, col) = (r as u32, c as u16);
                let owned = format_at(r, col);
                let fmt = owned.as_deref();
                match v {
                    Value::Null => {}
                    Value::Bool(b) => match fmt {
                        Some(f) => {
                            sheet.write_boolean_with_format(r, col, *b, f)?;
                        }
                        None => {
                            sheet.write_boolean(r, col, *b)?;
                        }
                    },
                    Value::Int(i) => match fmt {
                        Some(f) => {
                            sheet.write_number_with_format(r, col, *i as f64, f)?;
                        }
                        None => {
                            sheet.write_number(r, col, *i as f64)?;
                        }
                    },
                    Value::Float(x) => match fmt {
                        Some(f) => {
                            sheet.write_number_with_format(r, col, *x, f)?;
                        }
                        None => {
                            sheet.write_number(r, col, *x)?;
                        }
                    },
                    Value::Str(s) => {
                        // A string starting with `=` is a formula, as Laravel's value binder writes it.
                        if let Some(formula) = crate::ods_export::formula_body(s) {
                            match fmt {
                                Some(f) => {
                                    sheet.write_formula_with_format(r, col, formula, f)?;
                                }
                                None => {
                                    sheet.write_formula(r, col, formula)?;
                                }
                            }
                        } else if !s.is_empty() {
                            match fmt {
                                Some(f) => {
                                    sheet.write_string_with_format(r, col, s, f)?;
                                }
                                None => {
                                    sheet.write_string(r, col, s)?;
                                }
                            }
                        }
                    }
                }
            }
        }

        // Rich text: runs written over the cell's plain value. A cell without runs keeps its value.
        for rich in &spec.rich {
            if rich.runs.is_empty() || rich.row == 0 || rich.col == 0 || rich.row > 1_048_576 || !valid_column(rich.col) {
                continue;
            }
            let formats: Vec<Format> = rich.runs.iter().map(run_format).collect();
            let parts: Vec<(&Format, &str)> = formats.iter().zip(&rich.runs).map(|(f, r)| (f, r.text.as_str())).collect();
            // The cell's own style (column format, WithStyles) stays on the cell, as in PhpSpreadsheet.
            let (r0, c0) = ((rich.row - 1) as u32, (rich.col - 1) as u16);
            let cell_format = format_at(r0, c0).map(|f| f.into_owned()).unwrap_or_else(Format::new);
            sheet.write_rich_string_with_format(r0, c0, &parts, &cell_format)?;
        }

        // Drawings: images anchored to their cell, with the pixel offset and size PhpSpreadsheet gives.
        for d in &spec.drawings {
            let image = Image::new(&d.path)?;
            // PhpSpreadsheet sizes an image in its pixels, ignoring the file's DPI. `width()` and
            // `height()` are those pixels, so the sizes are kept exact by scaling for the DPI.
            let (raw_w, raw_h) = (image.width(), image.height());
            let (dpi_w, dpi_h) = (image.width_dpi(), image.height_dpi());
            // One given side keeps the aspect ratio of the pixels, as PhpSpreadsheet's setWidth/setHeight do
            // with resizeProportional; no side given keeps the pixel size.
            let (width, height) = match (d.width, d.height) {
                (Some(w), Some(h)) => (w as f64, h as f64),
                (Some(w), None) if raw_w > 0.0 => (w as f64, (raw_h * w as f64 / raw_w).round()),
                (None, Some(h)) if raw_h > 0.0 => ((raw_w * h as f64 / raw_h).round(), h as f64),
                _ => (raw_w, raw_h),
            };
            let image = if raw_w > 0.0 && raw_h > 0.0 {
                image
                    .set_scale_width(width * dpi_w / (96.0 * raw_w))
                    .set_scale_height(height * dpi_h / (96.0 * raw_h))
            } else {
                image
            };
            sheet.insert_image_with_offset((d.row - 1) as u32, (d.col - 1) as u16, &image, d.offset_x, d.offset_y)?;
        }

        // Charts: each series reads ranges of this sheet; the sheet name is the final (cleaned) one.
        for c in &spec.charts {
            let mut chart = Chart::new(chart_type(c.kind));
            let range = |r: crate::chart::CellRange| {
                ChartRange::new_from_range(name.as_str(), (r.first_row - 1) as u32, (r.first_col - 1) as u16, (r.last_row - 1) as u32, (r.last_col - 1) as u16)
            };
            for s in &c.series {
                let series = chart.add_series();
                if let Some(label) = &s.name {
                    series.set_name(label.as_str());
                }
                if let Some(cat) = s.categories {
                    series.set_categories(&range(cat));
                }
                series.set_values(&range(s.values));
            }
            chart.set_name(c.name.as_str());
            if let Some(title) = &c.title {
                chart.title().set_name(title.as_str());
            }
            if let Some(title) = &c.x_axis_title {
                chart.x_axis().set_name(title.as_str());
            }
            if let Some(title) = &c.y_axis_title {
                chart.y_axis().set_name(title.as_str());
            }
            match c.legend {
                None => {
                    chart.legend().set_hidden();
                }
                Some(position) => {
                    chart.legend().set_position(legend_position(position));
                }
            }
            let (width, height) = match c.bottom_right {
                Some((row, col, x, y)) => chart_extent(&spec.column_widths, (c.row, c.col, c.offset_x, c.offset_y), (row, col, x, y)),
                None => (c.width, c.height),
            };
            chart.set_width(width).set_height(height);
            sheet.insert_chart_with_offset((c.row - 1) as u32, (c.col - 1) as u16, &chart, c.offset_x, c.offset_y)?;
        }

        // Comments: notes on the cells of commentable columns.
        for comment in &spec.comments {
            if comment.text.is_empty() || comment.row == 0 || comment.col == 0 || comment.row > 1_048_576 || !valid_column(comment.col) {
                continue;
            }
            // PHP stores the author apart from the text; Excel (and rust_xlsxwriter by default) prefixes it.
            let note = Note::new(comment.text.as_str())
                .add_author_prefix(false)
                .set_author(comment.author.as_deref().unwrap_or("Author"));
            sheet.insert_note((comment.row - 1) as u32, (comment.col - 1) as u16, &note)?;
        }

        // Hyperlinks: an empty URL writes no link (PhpSpreadsheet does the same). A link on an empty cell
        // is not written either: XlsxWriter uses the URL as the text when the text is empty, which would
        // show a value PHP leaves empty (PORTING-RUST.md section 27).
        for link in &spec.links {
            if link.url.is_empty() || link.row == 0 || link.col == 0 || link.row > 1_048_576 || !valid_column(link.col) {
                continue;
            }
            let (r0, c0) = ((link.row - 1) as u32, (link.col - 1) as u16);
            let text = spec
                .grid
                .get(link.row - 1)
                .and_then(|row| row.get(link.col - 1))
                .map(|v| v.to_text())
                .unwrap_or_default();
            if text.is_empty() {
                continue;
            }
            // An explicit format: without one, rust_xlsxwriter styles the link blue and underlined, which PHP does not.
            let owned = format_at(r0, c0).map(|f| f.into_owned()).unwrap_or_else(Format::new);
            // Excel stores a tooltip of at most 255 UTF-16 units; PHP writes any length. A longer one is dropped.
            let tooltip = if link.tooltip.encode_utf16().count() <= 255 { link.tooltip.as_str() } else { "" };
            // A URL with no scheme (`relative/a.html`) is a relative file link in PHP. rust_xlsxwriter
            // rejects it, so it is written as `file://` + path, which it stores as a relative target.
            let target = if link.url.contains("://") || link.url.contains(':') {
                link.url.clone()
            } else {
                format!("file://{}", link.url)
            };
            sheet.write_url_with_options(r0, c0, target.as_str(), text, tooltip, Some(&owned))?;
        }

        // PhpSpreadsheet writes only `sheet="1"`. rust_xlsxwriter's defaults also lock objects and scenarios,
        // so both are allowed here to write the same protection as PHP.
        if let Some(password) = &spec.protection {
            let mut options = ProtectionOptions::new();
            options.edit_objects = true;
            options.edit_scenarios = true;
            sheet.protect_with_options(&options);
            if let Some(password) = password {
                sheet.protect_with_password(password);
            }
        }

        if let Some((r1, c1, r2, c2)) = spec.print_area {
            sheet.set_print_area((r1 - 1) as u32, (c1 - 1) as u16, (r2 - 1) as u32, (c2 - 1) as u16)?;
        }

        if let Some((row, col)) = spec.freeze {
            // (1, 1) freezes nothing and is not written; out-of-grid values are ignored.
            if row >= 1 && valid_column(col) && (row > 1 || col > 1) && row <= 1_048_576 {
                sheet.set_freeze_panes((row - 1) as u32, (col - 1) as u16)?;
            }
        }
    }
    let bytes = workbook.save_to_buffer()?;
    let bytes = patch_rich_colour_case(&bytes, specs)?;
    // Page breaks are written here, not by `set_page_breaks`: that drops a break at row 0 and rejects rows
    // PHP accepts (PORTING-RUST.md §50).
    let mut patches = Vec::new();
    for (i, spec) in specs.iter().enumerate() {
        if !spec.page_breaks.is_empty() {
            let max_col = spec.grid.iter().map(Vec::len).max().unwrap_or(0).max(1);
            let max = spec.print_area.map(|_| max_col);
            patches.push((format!("xl/worksheets/sheet{}.xml", i + 1), row_breaks_xml(&spec.page_breaks, max)));
        }
    }
    if patches.is_empty() {
        return Ok(bytes);
    }
    add_to_parts(&bytes, &patches)
}

/// Width and height in pixels between two corners of a chart, `(row, col, offset_x, offset_y)` each, 1-based.
/// Columns are as wide as rust_xlsxwriter makes them in pixels (§56); rows are 20 pixels. A corner before the
/// other gives 0.
fn chart_extent(column_widths: &[(usize, f64)], from: (usize, usize, u32, u32), to: (usize, usize, u32, u32)) -> (u32, u32) {
    let column_px = |col: usize| -> u64 {
        match column_widths.iter().rev().find(|(c, _)| *c == col) {
            Some((_, w)) if *w == 0.0 => 0,
            Some((_, w)) if *w < 1.0 => (w * 12.0).round() as u64,
            Some((_, w)) => (w * 7.0).round() as u64 + 5,
            None => 64,
        }
    };
    let row_px = |_: usize| -> u64 { 20 };
    let position = |index: usize, offset: u32, size: &dyn Fn(usize) -> u64| -> u64 {
        (1..index).map(size).sum::<u64>() + u64::from(offset)
    };
    let x0 = position(from.1, from.2, &column_px);
    let x1 = position(to.1, to.2, &column_px);
    let y0 = position(from.0, from.3, &row_px);
    let y1 = position(to.0, to.3, &row_px);
    (x1.saturating_sub(x0) as u32, y1.saturating_sub(y0) as u32)
}

/// A `rowBreaks` element as PhpSpreadsheet writes it: one `brk` per distinct row, with `max` (the last
/// column) only when the sheet has a print area. The id is the row the break follows.
fn row_breaks_xml(rows: &[usize], max: Option<usize>) -> String {
    let mut unique: Vec<usize> = Vec::new();
    for &row in rows {
        if !unique.contains(&row) {
            unique.push(row);
        }
    }
    let mut xml = format!("<rowBreaks count=\"{0}\" manualBreakCount=\"{0}\">", unique.len());
    for row in unique {
        match max {
            Some(m) => xml.push_str(&format!("<brk id=\"{row}\" man=\"1\" max=\"{m}\"/>")),
            None => xml.push_str(&format!("<brk id=\"{row}\" man=\"1\"/>")),
        }
    }
    xml.push_str("</rowBreaks>");
    xml
}

/// `edit(name, xml)` gives the new text of a part, or `None` to keep it.
type PartEdit<'a> = dyn Fn(&str, &str) -> Result<Option<String>, XlsxIoError> + 'a;

/// Rewrites the parts of a package with `edit`.
fn rewrite_parts(bytes: &[u8], edit: &PartEdit<'_>) -> Result<Vec<u8>, XlsxIoError> {
    use std::io::{Read, Write};
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).map_err(|e| XlsxIoError::Read(e.to_string()))?;
    let mut out = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
    for i in 0..archive.len() {
        let mut file = archive.by_index(i).map_err(|e| XlsxIoError::Read(e.to_string()))?;
        let name = file.name().map_err(|e| XlsxIoError::Read(e.to_string()))?.to_string();
        let mut data = Vec::new();
        file.read_to_end(&mut data).map_err(|e| XlsxIoError::Read(e.to_string()))?;
        if name.ends_with(".xml") {
            let xml = String::from_utf8(data.clone()).map_err(|e| XlsxIoError::Read(e.to_string()))?;
            if let Some(new) = edit(&name, &xml)? {
                data = new.into_bytes();
            }
        }
        out.start_file(name, options).map_err(|e| XlsxIoError::Read(e.to_string()))?;
        out.write_all(&data).map_err(|e| XlsxIoError::Read(e.to_string()))?;
    }
    Ok(out.finish().map_err(|e| XlsxIoError::Read(e.to_string()))?.into_inner())
}

/// Inserts each element into its part of the package, before the first element that the schema orders after
/// `rowBreaks` (or before `</worksheet>`).
fn add_to_parts(bytes: &[u8], patches: &[(String, String)]) -> Result<Vec<u8>, XlsxIoError> {
    const AFTER: [&str; 13] = [
        "<colBreaks", "<customProperties", "<cellWatches", "<ignoredErrors", "<smartTags", "<drawing",
        "<legacyDrawing", "<legacyDrawingHF", "<picture", "<oleObjects", "<controls", "<webPublishItems",
        "<tableParts",
    ];
    rewrite_parts(bytes, &|name, xml| {
        let Some((_, element)) = patches.iter().find(|(part, _)| part == name) else {
            return Ok(None);
        };
        let at = AFTER
            .iter()
            .filter_map(|tag| xml.find(tag))
            .min()
            .or_else(|| xml.rfind("</worksheet>"))
            .ok_or_else(|| XlsxIoError::Read(format!("no end of worksheet in {name}")))?;
        Ok(Some(format!("{}{}{}", &xml[..at], element, &xml[at..])))
    })
}

/// The style of each cell that a `WithStyles` range covers, by 1-based `(row, column)`: the styles of the
/// ranges merged per cell in declaration order (PhpSpreadsheet `applyFromArray`). Empty cells beyond the data
/// are styled only up to the widest data row (see the XLSX writer).
pub fn cell_styles_of(grid: &[Vec<Value>], styles: &[(StyleRange, CellStyle)]) -> BTreeMap<(usize, usize), CellStyle> {
    let highest_row = grid.len();
    let data_width = grid.iter().map(|r| r.len()).max().unwrap_or(0);
    let row_last_col = |row: usize| -> usize {
        grid.get(row.wrapping_sub(1)).map_or(0, |cells| {
            cells.iter().rposition(|v| *v != Value::Null).map_or(0, |i| i + 1)
        })
    };
    let mut cell_styles: BTreeMap<(usize, usize), CellStyle> = BTreeMap::new();
    for (range, style) in styles {
        let bounds = range.bounds(row_last_col);
        for (r, c) in range.cells(highest_row, data_width, row_last_col) {
            cell_styles.entry((r, c)).or_default().merge(&style.for_cell(bounds, r, c));
        }
    }
    cell_styles
}

/// rust_xlsxwriter writes every rich text colour as `FF` and six digits in uppercase. PhpSpreadsheet writes
/// `ff` and the digits as the source had them (`ff0000` from `red`, `FF0000` from `#FF0000`), so the XLSX
/// of the same HTML differs in case (PORTING-RUST.md §54). The colours of each shared string are rewritten
/// to match its runs in order. When two cells with different colour case share one shared string, the first
/// cell decides.
fn patch_rich_colour_case(bytes: &[u8], specs: &[SheetSpec]) -> Result<Vec<u8>, XlsxIoError> {
    // (sheet part, A1 reference, shared string index, colours) of each rich cell with a source colour.
    let mut cells: Vec<(String, String, usize, Vec<Option<String>>)> = Vec::new();
    for (i, spec) in specs.iter().enumerate() {
        if !spec.rich.iter().any(|r| r.runs.iter().any(|run| run.colour_text.is_some())) {
            continue;
        }
        let part = format!("xl/worksheets/sheet{}.xml", i + 1);
        let index_of = shared_string_cells(bytes, &part)?;
        for rich in &spec.rich {
            if rich.runs.iter().all(|run| run.colour_text.is_none()) {
                continue;
            }
            if let Some(&index) = index_of.get(&(rich.row, rich.col)) {
                let reference = rust_xlsxwriter::utility::row_col_to_cell((rich.row - 1) as u32, (rich.col - 1) as u16);
                let colours = rich.runs.iter().map(|run| run.colour_text.clone()).collect();
                cells.push((part.clone(), reference, index, colours));
            }
        }
    }
    if cells.is_empty() {
        return Ok(bytes.to_vec());
    }
    // The first colours seen for a shared string keep its index. A cell with other colours (PhpSpreadsheet writes
    // `#FF0000` and `#ff0000` as two strings) gets a new entry after the existing ones (PORTING-RUST.md §54).
    let base = shared_string_count(bytes)?;
    let mut kept: HashMap<usize, Vec<Option<String>>> = HashMap::new();
    // New entries: (index of the entry they copy, colours).
    let mut extra: Vec<(usize, Vec<Option<String>>)> = Vec::new();
    let mut retarget: HashMap<String, Vec<(String, usize)>> = HashMap::new();
    for (part, reference, index, colours) in cells {
        let target = match kept.get(&index) {
            None => {
                kept.insert(index, colours);
                index
            }
            Some(first) if *first == colours => index,
            Some(_) => match extra.iter().position(|(from, c)| *from == index && *c == colours) {
                Some(k) => base + k,
                None => {
                    extra.push((index, colours));
                    base + extra.len() - 1
                }
            },
        };
        if target != index {
            retarget.entry(part).or_default().push((reference, target));
        }
    }
    rewrite_parts(bytes, &|name, xml| {
        if name == "xl/sharedStrings.xml" {
            let mut out = recolour_shared_strings(xml, &kept);
            if !extra.is_empty() {
                out = append_shared_strings(&out, &extra);
            }
            return Ok(Some(out));
        }
        match retarget.get(name) {
            Some(moves) => {
                let mut out = xml.to_string();
                for (reference, index) in moves {
                    out = retarget_cell(&out, reference, *index);
                }
                Ok(Some(out))
            }
            None => Ok(None),
        }
    })
}

/// The number of shared strings in the table, from its `<si>` elements.
fn shared_string_count(bytes: &[u8]) -> Result<usize, XlsxIoError> {
    use std::io::Read;
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).map_err(|e| XlsxIoError::Read(e.to_string()))?;
    let mut xml = String::new();
    if let Ok(mut file) = archive.by_name("xl/sharedStrings.xml") {
        file.read_to_string(&mut xml).map_err(|e| XlsxIoError::Read(e.to_string()))?;
    }
    Ok(xml.matches("<si>").count())
}

/// Appends a copy of each entry in `extra`, recoloured, and raises `uniqueCount` to match.
fn append_shared_strings(xml: &str, extra: &[(usize, Vec<Option<String>>)]) -> String {
    let mut items = String::new();
    for (from, colours) in extra {
        if let Some(item) = nth_shared_string(xml, *from) {
            items.push_str(&recolour_item(item, colours));
        }
    }
    let mut out = xml.replacen("</sst>", &format!("{items}</sst>"), 1);
    let total = out.matches("<si>").count();
    if let Some(at) = out.find("uniqueCount=\"") {
        let value_start = at + "uniqueCount=\"".len();
        if let Some(close) = out[value_start..].find('"') {
            let value_end = value_start + close;
            out.replace_range(value_start..value_end, &total.to_string());
        }
    }
    out
}

/// The `<si>` element with index `n` in a shared string table.
fn nth_shared_string(xml: &str, n: usize) -> Option<&str> {
    xml.match_indices("<si>").nth(n).and_then(|(at, _)| {
        let close = xml[at..].find("</si>")?;
        Some(&xml[at..at + close + "</si>".len()])
    })
}

/// Points the value of the cell `reference` in a sheet part at shared string `index`.
fn retarget_cell(xml: &str, reference: &str, index: usize) -> String {
    let needle = format!("r=\"{reference}\"");
    let Some(at) = xml.find(&needle) else { return xml.to_string() };
    let Some(v) = xml[at..].find("<v>").map(|p| at + p) else { return xml.to_string() };
    let value_start = v + "<v>".len();
    let Some(close) = xml[value_start..].find("</v>") else { return xml.to_string() };
    let value_end = value_start + close;
    format!("{}{}{}", &xml[..value_start], index, &xml[value_end..])
}

/// The shared string index of each cell of a sheet part, by 1-based `(row, column)`.
fn shared_string_cells(bytes: &[u8], part: &str) -> Result<HashMap<(usize, usize), usize>, XlsxIoError> {
    use quick_xml::events::Event;
    use quick_xml::Reader;
    use std::io::Read;
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).map_err(|e| XlsxIoError::Read(e.to_string()))?;
    let mut xml = String::new();
    match archive.by_name(part) {
        Ok(mut file) => {
            file.read_to_string(&mut xml).map_err(|e| XlsxIoError::Read(e.to_string()))?;
        }
        Err(_) => return Ok(HashMap::new()),
    }
    let mut reader = Reader::from_str(&xml);
    let mut out = HashMap::new();
    let mut current: Option<(usize, usize)> = None;
    let mut in_value = false;
    loop {
        match reader.read_event().map_err(|e| XlsxIoError::Read(e.to_string()))? {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "c" => {
                let is_shared = e.attributes().flatten().any(|a| a.key.as_ref() == "t" && a.value.as_ref() == "s");
                let cell = e.attributes().flatten().find(|a| a.key.as_ref() == "r").and_then(|a| {
                    crate::column_ref::parse_cell(a.value.as_ref())
                });
                current = if is_shared { cell } else { None };
            }
            Event::Start(e) if e.local_name().as_ref() == "v" => in_value = current.is_some(),
            Event::Text(t) if in_value => {
                // A shared string index is a plain number, so it needs no unescaping.
                let text: &str = t.as_ref();
                if let (Some(cell), Ok(index)) = (current, text.trim().parse::<usize>()) {
                    out.insert(cell, index);
                }
                in_value = false;
            }
            Event::End(e) if e.local_name().as_ref() == "c" => current = None,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(out)
}

/// Rewrites the colours of the shared strings in `wanted`, run by run. A shared string whose number of colours
/// does not match its runs is left as it is.
fn recolour_shared_strings(xml: &str, wanted: &HashMap<usize, Vec<Option<String>>>) -> String {
    const OPEN: &str = "<si>";
    const CLOSE: &str = "</si>";
    let mut out = String::with_capacity(xml.len());
    let mut rest = xml;
    let mut index = 0usize;
    while let Some(start) = rest.find(OPEN) {
        let Some(len) = rest[start..].find(CLOSE) else { break };
        let end = start + len + CLOSE.len();
        out.push_str(&rest[..start]);
        let item = &rest[start..end];
        match wanted.get(&index) {
            Some(colours) => out.push_str(&recolour_item(item, colours)),
            None => out.push_str(item),
        }
        rest = &rest[end..];
        index += 1;
    }
    out.push_str(rest);
    out
}

/// One `<si>`: its `<color rgb="FFRRGGBB"/>` elements, in run order, get `ff` and the source digits.
fn recolour_item(item: &str, colours: &[Option<String>]) -> String {
    const TAG: &str = "<color rgb=\"";
    let count = item.matches(TAG).count();
    if count != colours.len() {
        return item.to_string();
    }
    let mut out = String::with_capacity(item.len());
    let mut rest = item;
    let mut run = 0usize;
    while let Some(at) = rest.find(TAG) {
        let value_start = at + TAG.len();
        let Some(close) = rest[value_start..].find('"') else { break };
        let value_end = value_start + close;
        out.push_str(&rest[..value_start]);
        match (&colours[run], rest[value_start..value_end].len()) {
            (Some(text), 8) => out.push_str(&format!("ff{text}")),
            _ => out.push_str(&rest[value_start..value_end]),
        }
        rest = &rest[value_end..];
        run += 1;
    }
    out.push_str(rest);
    out
}

/// Writes plain sheets `(title, grid)` with no column formats, widths or freeze pane.
pub fn write_sheets(sheets: &[(String, Vec<Vec<Value>>)]) -> Result<Vec<u8>, XlsxIoError> {
    let specs: Vec<SheetSpec> = sheets
        .iter()
        .map(|(title, grid)| SheetSpec {
            title: title.clone(),
            grid: grid.clone(),
            ..Default::default()
        })
        .collect();
    write_sheet_specs(&specs)
}

/// Single-sheet convenience: optional headings followed by rows.
pub fn write_xlsx(
    sheet_title: &str,
    headings: Option<&[String]>,
    rows: &[Vec<Value>],
) -> Result<Vec<u8>, XlsxIoError> {
    let mut grid: Vec<Vec<Value>> = Vec::new();
    if let Some(h) = headings {
        grid.push(h.iter().map(|s| Value::Str(s.clone())).collect());
    }
    grid.extend(rows.iter().cloned());
    write_sheets(&[(sheet_title.to_string(), grid)])
}

/// Reads every sheet of an XLSX file as `(name, grid)` in workbook order.
///
/// calamine trims leading empty rows and columns; they are re-added here so the
/// grid index matches worksheet coordinates, as PhpSpreadsheet does.
/// Sheets read from a workbook: `(title, rows)` pairs.
pub type Sheets = Vec<(String, Vec<Vec<Value>>)>;

pub fn read_xlsx_sheets(bytes: &[u8]) -> Result<Sheets, XlsxIoError> {
    read_xlsx_sheets_with_links(bytes).map(|(sheets, _)| sheets)
}

/// Like `read_xlsx_sheets`, also returning each sheet's hyperlinks. Only the first cell of a link's
/// range is used, and a link with no external target (an internal `location`) has an empty URL.
pub fn read_xlsx_sheets_with_links(bytes: &[u8]) -> Result<(Sheets, Vec<Vec<CellLink>>), XlsxIoError> {
    let mut wb: Xlsx<Cursor<Vec<u8>>> = open_workbook_from_rs(Cursor::new(bytes.to_vec()))
        .map_err(|e: calamine::XlsxError| XlsxIoError::Read(e.to_string()))?;
    let names = wb.sheet_names();
    let mut out = Vec::new();
    let mut links_out = Vec::new();
    for (sheet_no, name) in names.into_iter().enumerate() {
        let links = wb
            // A malformed link must not fail the import of the data: such links are read as none.
            .hyperlinks_by_sheet_name(&name)
            .unwrap_or_default()
            .into_iter()
            .map(|h| CellLink {
                row: h.range.start.0 as usize + 1,
                col: h.range.start.1 as usize + 1,
                url: h.target.unwrap_or_default(),
                tooltip: h.tooltip.unwrap_or_default(),
            })
            .collect();
        links_out.push(links);
        let range = wb
            .worksheet_range(&name)
            .map_err(|e| XlsxIoError::Read(e.to_string()))?;
        let mut grid = range_grid(&range);
        place_formulas(&mut wb, &name, &mut grid);
        apply_big_integers(bytes, &format!("xl/worksheets/sheet{}.xml", sheet_no + 1), &mut grid);
        out.push((name, grid));
    }
    Ok((out, links_out))
}

/// Puts each formula cell's text in the grid as `=formula`, as Laravel's import reads it (the
/// formula, not its cached result). Shared formulas are expanded by calamine. A sheet whose
/// formulas cannot be read keeps its values.
fn place_formulas<RS: std::io::Read + std::io::Seek, W: Reader<RS>>(wb: &mut W, name: &str, grid: &mut Vec<Vec<Value>>) {
    let Ok(formulas) = wb.worksheet_formula(name) else {
        return;
    };
    let Some((start_row, start_col)) = formulas.start().map(|(r, c)| (r as usize, c as usize)) else {
        return;
    };
    for (r, row) in formulas.rows().enumerate() {
        for (c, text) in row.iter().enumerate() {
            if text.is_empty() {
                continue;
            }
            let (row_index, col_index) = (start_row + r, start_col + c);
            if grid.len() <= row_index {
                grid.resize(row_index + 1, Vec::new());
            }
            let line = &mut grid[row_index];
            if line.len() <= col_index {
                line.resize(col_index + 1, Value::Null);
            }
            line[col_index] = Value::Str(format!("={text}"));
        }
    }
}

/// A calamine range as a grid (`grid[0]` = worksheet row 1), with the range's offset as empty rows and cells.
fn range_grid(range: &Range<Data>) -> Vec<Vec<Value>> {
    let (start_row, start_col) = range
        .start()
        .map(|(r, c)| (r as usize, c as usize))
        .unwrap_or((0, 0));
    let mut grid: Vec<Vec<Value>> = vec![Vec::new(); start_row];
    for row in range.rows() {
        let mut line = vec![Value::Null; start_col];
        line.extend(row.iter().map(data_to_value));
        grid.push(line);
    }
    grid
}

/// Integers above 2^53 are not exact as `f64`, which calamine reads every XLSX number as. PhpSpreadsheet reads
/// such a cell's text as an int (`Reader\Xlsx`: `is_numeric`, then `+= 0`), so the exact integer is put back
/// here for the numeric cells of a sheet part, when it fits in an i64 (PORTING-RUST.md §55).
fn apply_big_integers(bytes: &[u8], part: &str, grid: &mut [Vec<Value>]) {
    let Ok(cells) = numeric_text_cells(bytes, part) else {
        return;
    };
    for ((row, col), text) in cells {
        let Ok(int) = text.parse::<i64>() else {
            continue;
        };
        if int.unsigned_abs() < 1u64 << 53 {
            continue;
        }
        let Some(Value::Float(_)) = grid.get(row - 1).and_then(|line| line.get(col - 1)) else {
            continue;
        };
        grid[row - 1][col - 1] = Value::Int(int);
    }
}

/// The raw `<v>` text of each numeric cell (no `t` attribute or `t="n"`) of a sheet part, by 1-based `(row, col)`.
fn numeric_text_cells(bytes: &[u8], part: &str) -> Result<HashMap<(usize, usize), String>, XlsxIoError> {
    use quick_xml::events::Event;
    use quick_xml::Reader;
    use std::io::Read;
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).map_err(|e| XlsxIoError::Read(e.to_string()))?;
    let mut xml = String::new();
    match archive.by_name(part) {
        Ok(mut file) => {
            file.read_to_string(&mut xml).map_err(|e| XlsxIoError::Read(e.to_string()))?;
        }
        Err(_) => return Ok(HashMap::new()),
    }
    let mut reader = Reader::from_str(&xml);
    let mut out = HashMap::new();
    let mut current: Option<(usize, usize)> = None;
    let mut in_value = false;
    loop {
        match reader.read_event().map_err(|e| XlsxIoError::Read(e.to_string()))? {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "c" => {
                let numeric = e
                    .attributes()
                    .flatten()
                    .find(|a| a.key.as_ref() == "t")
                    .is_none_or(|a| a.value.as_ref() == "n");
                let cell = e.attributes().flatten().find(|a| a.key.as_ref() == "r").and_then(|a| {
                    crate::column_ref::parse_cell(a.value.as_ref())
                });
                current = if numeric { cell } else { None };
            }
            Event::Start(e) if e.local_name().as_ref() == "v" => in_value = current.is_some(),
            Event::Text(t) if in_value => {
                let text: &str = t.as_ref();
                if let Some(cell) = current {
                    out.insert(cell, text.trim().to_string());
                }
                in_value = false;
            }
            Event::End(e) if e.local_name().as_ref() == "c" => current = None,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(out)
}

/// Reads an XLS workbook (BIFF8) into sheets, as XLSX is read: values, and formula text for formula cells.
/// Hyperlinks and rich text are not read from XLS, so those cells keep their plain text.
/// The width and height in pixels a drawing is shown at. One given side keeps the image's aspect ratio, and
/// no side keeps the image's own pixels, as `Worksheet\Drawing` sizes it with `resizeProportional` (§41).
pub fn drawing_pixel_size(path: &str, width: Option<u32>, height: Option<u32>) -> Result<(u32, u32), XlsxIoError> {
    let image = Image::new(path)?;
    let (raw_w, raw_h) = (image.width(), image.height());
    let (w, h) = match (width, height) {
        (Some(w), Some(h)) => (w as f64, h as f64),
        (Some(w), None) if raw_w > 0.0 => (w as f64, (raw_h * w as f64 / raw_w).round()),
        (None, Some(h)) if raw_h > 0.0 => ((raw_w * h as f64 / raw_h).round(), h as f64),
        _ => (raw_w, raw_h),
    };
    Ok((w.round() as u32, h.round() as u32))
}

pub fn read_xls_sheets(bytes: &[u8]) -> Result<Sheets, XlsxIoError> {
    let mut wb: Xls<Cursor<Vec<u8>>> = Xls::new(Cursor::new(bytes.to_vec())).map_err(|e| XlsxIoError::Read(e.to_string()))?;
    let names = wb.sheet_names();
    let mut out = Vec::with_capacity(names.len());
    for name in names {
        let range = wb.worksheet_range(&name).map_err(|e| XlsxIoError::Read(e.to_string()))?;
        let mut grid = range_grid(&range);
        place_formulas(&mut wb, &name, &mut grid);
        out.push((name, grid));
    }
    Ok(out)
}

/// Reads the first sheet of an XLSX file into a grid (`grid[0]` = worksheet row 1).
pub fn read_xlsx(bytes: &[u8]) -> Result<Vec<Vec<Value>>, XlsxIoError> {
    read_xlsx_sheets(bytes)?
        .into_iter()
        .next()
        .map(|(_, grid)| grid)
        .ok_or_else(|| XlsxIoError::Read("workbook has no sheets".into()))
}

fn data_to_value(d: &Data) -> Value {
    match d {
        Data::Empty => Value::Null,
        Data::Bool(b) => Value::Bool(*b),
        Data::Int(i) => Value::Int(*i),
        // A whole number is an int, as Laravel's import gives it; date-formatted cells come back as
        // their serial number, typed the same way.
        Data::Float(f) => crate::value::number_value(*f),
        Data::DateTime(dt) => crate::value::number_value(dt.as_f64()),
        Data::String(s) => Value::Str(s.clone()),
        other => Value::Str(other.to_string()),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn chart_extent_between_two_corners_matches_excel_columns() {
        // E1 to K16 with the default offsets of 10 pixels: columns E to J are 64 pixels each, rows 20.
        assert_eq!(chart_extent(&[], (1, 5, 0, 0), (16, 11, 10, 10)), (394, 310));
        // Column F at width 12 is 12 * 7 + 5 = 89 pixels; B at 20 is 145 pixels (before E, so no effect).
        assert_eq!(chart_extent(&[(2, 20.0), (6, 12.0)], (1, 5, 0, 0), (16, 11, 10, 10)), (394 - 64 + 89, 310));
        // A corner before the other gives no size.
        assert_eq!(chart_extent(&[], (5, 5, 0, 0), (1, 1, 0, 0)), (0, 0));
    }

    #[test]
    fn rich_colours_keep_the_case_of_their_source() {
        use crate::rich_text::RichRun;
        let run = |text: &str, colour: Option<&str>| RichRun {
            text: text.into(),
            color: colour.and_then(|c| u32::from_str_radix(c, 16).ok()),
            colour_text: colour.map(str::to_string),
            ..Default::default()
        };
        let spec = SheetSpec {
            title: "S".into(),
            grid: vec![vec![Value::Str("x".into())], vec![Value::Str("y".into())]],
            rich: vec![
                CellRich { row: 1, col: 1, runs: vec![run("ab", Some("00Ff00")), run("cd", None)] },
                CellRich { row: 2, col: 1, runs: vec![run("ef", Some("ff0000"))] },
            ],
            ..Default::default()
        };
        let bytes = write_sheet_specs(&[spec]).unwrap();
        let sst = {
            let mut zip = zip::ZipArchive::new(std::io::Cursor::new(&bytes)).unwrap();
            let mut xml = String::new();
            std::io::Read::read_to_string(&mut zip.by_name("xl/sharedStrings.xml").unwrap(), &mut xml).unwrap();
            xml
        };
        assert!(sst.contains("<color rgb=\"ff00Ff00\"/>"), "{sst}");
        assert!(sst.contains("<color rgb=\"FF000000\"/>"), "a run without a source colour keeps the default: {sst}");
        assert!(sst.contains("<color rgb=\"ffff0000\"/>"), "{sst}");
    }

    #[test]
    fn integers_above_2_53_are_read_exactly_like_phpspreadsheet() {
        // PhpSpreadsheet reads a numeric cell's text as an int, so 9007199254740993 stays exact (§55).
        let grid = vec![vec![Value::Float(9_007_199_254_740_994.0)], vec![Value::Float(1.5)]];
        let bytes = write_sheets(&[("S".to_string(), grid)]).unwrap();
        let edited = rewrite_parts(&bytes, &|name, xml| {
            Ok(if name == "xl/worksheets/sheet1.xml" { Some(xml.replace("9007199254740994", "9007199254740993")) } else { None })
        })
        .unwrap();
        let (sheets, _) = read_xlsx_sheets_with_links(&edited).unwrap();
        let grid = &sheets[0].1;
        assert_eq!(grid[0][0], Value::Int(9_007_199_254_740_993));
        assert_eq!(grid[1][0], Value::Float(1.5), "a non-integer stays a float");
    }

    #[test]
    fn colour_case_that_differs_gets_its_own_shared_string() {
        // PhpSpreadsheet writes `#FF0000` and `#ff0000` as two shared strings (PORTING-RUST.md §54).
        use crate::rich_text::RichRun;
        let run = |colour: &str| RichRun {
            text: "x".into(),
            color: u32::from_str_radix(colour, 16).ok(),
            colour_text: Some(colour.to_string()),
            ..Default::default()
        };
        let spec = SheetSpec {
            title: "S".into(),
            grid: vec![vec![Value::Str("x".into())], vec![Value::Str("x".into())], vec![Value::Str("x".into())]],
            rich: vec![
                CellRich { row: 1, col: 1, runs: vec![run("FF0000")] },
                CellRich { row: 2, col: 1, runs: vec![run("ff0000")] },
                CellRich { row: 3, col: 1, runs: vec![run("FF0000")] },
            ],
            ..Default::default()
        };
        let bytes = write_sheet_specs(&[spec]).unwrap();
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(&bytes)).unwrap();
        let read = |zip: &mut zip::ZipArchive<std::io::Cursor<&Vec<u8>>>, name: &str| {
            let mut xml = String::new();
            std::io::Read::read_to_string(&mut zip.by_name(name).unwrap(), &mut xml).unwrap();
            xml
        };
        let sst = read(&mut zip, "xl/sharedStrings.xml");
        let sheet = read(&mut zip, "xl/worksheets/sheet1.xml");
        assert_eq!(sst.matches("<si>").count(), 2, "{sst}");
        assert!(sst.contains("<color rgb=\"ffFF0000\"/>") && sst.contains("<color rgb=\"ffff0000\"/>"), "{sst}");
        assert!(sst.contains("uniqueCount=\"2\""), "{sst}");
        let value_of = |reference: &str| {
            let at = sheet.find(&format!("r=\"{reference}\"")).unwrap();
            let v = sheet[at..].find("<v>").unwrap() + at + 3;
            sheet[v..].split("</v>").next().unwrap().to_string()
        };
        assert_eq!(value_of("A1"), "0");
        assert_eq!(value_of("A2"), "1");
        assert_eq!(value_of("A3"), "0");
    }

    #[test]
    fn xlsx_roundtrip() {
        let headings = vec!["Name".to_string(), "Qty".to_string(), "Ok".to_string()];
        let rows = vec![
            vec![Value::Str("Ann".into()), Value::Int(3), Value::Bool(true)],
            vec![Value::Str("Bob".into()), Value::Float(2.5), Value::Null],
        ];
        let bytes = write_xlsx("Sheet A/B", Some(&headings), &rows).unwrap();
        let grid = read_xlsx(&bytes).unwrap();
        assert_eq!(grid.len(), 3);
        assert_eq!(grid[0][0], Value::Str("Name".into()));
        assert_eq!(grid[1][0], Value::Str("Ann".into()));
        assert_eq!(grid[1][1], Value::Int(3));
        assert_eq!(grid[1][2], Value::Bool(true));
        assert_eq!(grid[2][1], Value::Float(2.5));
    }

    #[test]
    fn hyperlinks_round_trip_with_text_and_tooltip() {
        let spec = SheetSpec {
            title: "Links".into(),
            grid: vec![
                vec![Value::Str("Site".into()), Value::Str("Note".into())],
                vec![Value::Str("https://x.test/a".into()), Value::Str("Beta".into())],
                vec![Value::Str("".into()), Value::Str("Gamma".into())],
            ],
            links: vec![
                CellLink { row: 2, col: 1, url: "https://x.test/a".into(), tooltip: "https://x.test/a".into() },
                CellLink { row: 2, col: 2, url: "https://example.com".into(), tooltip: "Open it".into() },
                // An empty URL writes no link.
                CellLink { row: 3, col: 1, url: String::new(), tooltip: "ignored".into() },
            ],
            ..Default::default()
        };
        let bytes = write_sheet_specs(&[spec]).unwrap();
        let (sheets, links) = read_xlsx_sheets_with_links(&bytes).unwrap();
        assert_eq!(sheets[0].1[1][1], Value::Str("Beta".into()), "the link keeps the cell text");
        let got: Vec<(usize, usize, &str, &str)> = links[0]
            .iter()
            .map(|l| (l.row, l.col, l.url.as_str(), l.tooltip.as_str()))
            .collect();
        assert_eq!(got, vec![(2, 1, "https://x.test/a", "https://x.test/a"), (2, 2, "https://example.com", "Open it")]);
    }

    #[test]
    fn hyperlink_tooltip_limit_and_relative_urls() {
        let long = "t".repeat(300);
        let spec = SheetSpec {
            title: "L".into(),
            grid: vec![vec![Value::Str("https://x.test".into()), Value::Str("b".into())]],
            links: vec![
                CellLink { row: 1, col: 1, url: "https://x.test".into(), tooltip: long },
                // A URL without a scheme is a relative file link, as PHP writes it (`file://` + path here).
                CellLink { row: 1, col: 2, url: "Beta.html".into(), tooltip: String::new() },
            ],
            ..Default::default()
        };
        let bytes = write_sheet_specs(&[spec]).unwrap();
        let (_, links) = read_xlsx_sheets_with_links(&bytes).unwrap();
        assert_eq!(links[0][1].url, "Beta.html", "a relative link keeps its path");
        let ok = SheetSpec {
            title: "L".into(),
            grid: vec![vec![Value::Str("https://x.test".into())]],
            links: vec![CellLink { row: 1, col: 1, url: "https://x.test".into(), tooltip: "t".repeat(300) }],
            ..Default::default()
        };
        let bytes = write_sheet_specs(&[ok]).unwrap();
        let (_, links) = read_xlsx_sheets_with_links(&bytes).unwrap();
        assert_eq!(links[0][0].url, "https://x.test");
        assert_eq!(links[0][0].tooltip, "", "a tooltip over Excel's 255 units is dropped");
    }

    #[test]
    fn long_and_unusual_titles_do_not_fail() {
        let emoji_title: String = "😀".repeat(32);
        let rows = vec![vec![Value::Int(1)]];
        assert!(write_xlsx(&emoji_title, None, &rows).is_ok());
        assert!(write_xlsx("'lead and trail'", None, &rows).is_ok());
    }

    #[test]
    fn duplicate_title_after_truncation_stays_unique() {
        let long: String = "A".repeat(31);
        let bytes = write_sheets(&[
            (long.clone(), vec![vec![Value::Int(1)]]),
            (long.clone(), vec![vec![Value::Int(2)]]),
        ])
        .unwrap();
        let sheets = read_xlsx_sheets(&bytes).unwrap();
        assert_eq!(sheets.len(), 2);
        assert_ne!(sheets[0].0, sheets[1].0);
        assert!(sheets[1].0.chars().count() <= 31);
    }

    #[test]
    fn drawings_are_written_with_their_anchor_and_size() {
        use crate::drawing::Drawing;
        struct WithImages;
        impl crate::export::Export for WithImages {
            fn rows(&self) -> Vec<Vec<Value>> {
                vec![vec![Value::Str("Name".into())]]
            }
            fn drawings(&self) -> Vec<Drawing> {
                vec![
                    Drawing { path: image_path(), coordinates: "B2".into(), offset_x: 5, offset_y: 3, width: Some(40), height: None },
                    Drawing { path: image_path(), coordinates: "D5".into(), offset_x: 0, offset_y: 0, width: None, height: Some(24) },
                ]
            }
        }
        let bytes = crate::export::export_bytes(&WithImages, crate::export::Format::Xlsx).unwrap();
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        let mut drawing = String::new();
        std::io::Read::read_to_string(&mut zip.by_name("xl/drawings/drawing1.xml").unwrap(), &mut drawing).unwrap();
        assert_eq!(drawing.matches("<xdr:pic>").count(), 2);
        assert!(zip.by_name("xl/media/image1.png").is_ok());
    }

    #[test]
    fn drawing_on_a_missing_file_or_bad_cell_is_an_error() {
        use crate::drawing::Drawing;
        struct Missing;
        impl crate::export::Export for Missing {
            fn rows(&self) -> Vec<Vec<Value>> {
                vec![vec![Value::Int(1)]]
            }
            fn drawings(&self) -> Vec<Drawing> {
                vec![Drawing { path: "no/such/file.png".into(), coordinates: "A1".into(), offset_x: 0, offset_y: 0, width: None, height: None }]
            }
        }
        assert!(matches!(
            crate::export::export_bytes(&Missing, crate::export::Format::Xlsx),
            Err(crate::export::ExportError::DrawingFileNotFound(_))
        ));
        struct BadCell;
        impl crate::export::Export for BadCell {
            fn rows(&self) -> Vec<Vec<Value>> {
                vec![vec![Value::Int(1)]]
            }
            fn drawings(&self) -> Vec<Drawing> {
                vec![Drawing { path: image_path(), coordinates: "A0".into(), offset_x: 0, offset_y: 0, width: None, height: None }]
            }
        }
        assert!(matches!(
            crate::export::export_bytes(&BadCell, crate::export::Format::Xlsx),
            Err(crate::export::ExportError::InvalidDrawingCoordinates(_))
        ));
    }

    fn image_path() -> String {
        concat!(env!("CARGO_MANIFEST_DIR"), "/tests/fixtures/pixel.png").to_string()
    }

    #[test]
    fn xls_round_trip_reads_values_and_rejects_other_files() {
        use crate::export::{export_workbook, Export, Format};
        struct Two;
        impl Export for Two {
            fn title(&self) -> Option<String> {
                Some("Data".into())
            }
            fn rows(&self) -> Vec<Vec<Value>> {
                vec![vec![Value::Str("a".into()), Value::Int(3), Value::Float(2.5)], vec![Value::Str("€ x".into()), Value::Bool(true)]]
            }
        }
        let bytes = export_workbook(&[&Two], Format::Xls).unwrap();
        let sheets = read_xls_sheets(&bytes).unwrap();
        assert_eq!(sheets.len(), 1);
        assert_eq!(sheets[0].0, "Data");
        assert_eq!(
            sheets[0].1,
            vec![
                vec![Value::Str("a".into()), Value::Int(3), Value::Float(2.5)],
                // The range is rectangular, as for XLSX: the short row is padded with empty cells.
                vec![Value::Str("€ x".into()), Value::Bool(true), Value::Null],
            ]
        );
        assert!(read_xls_sheets(b"not a workbook").is_err());
    }

    #[test]
    fn formula_cells_are_read_as_their_text() {
        struct Formulas;
        impl crate::export::Export for Formulas {
            fn rows(&self) -> Vec<Vec<Value>> {
                vec![vec![Value::Str("=1+2".into()), Value::Str("=SUM(A1:A2)".into()), Value::Int(3)]]
            }
        }
        let bytes = crate::export::export_workbook(&[&Formulas], crate::export::Format::Xlsx).unwrap();
        let (sheets, _) = read_xlsx_sheets_with_links(&bytes).unwrap();
        assert_eq!(sheets[0].1[0], vec![Value::Str("=1+2".into()), Value::Str("=SUM(A1:A2)".into()), Value::Int(3)]);
    }

    #[test]
    fn sheet_names_are_cleaned_and_unique_for_every_format() {
        let names = sheet_names(&[
            "a/b:c*d?[e]".to_string(),
            "X".to_string(),
            "x".to_string(),
            String::new(),
            "y".repeat(40),
        ]);
        assert_eq!(names[0], "abcde");
        assert_eq!(names[1], "X");
        assert_eq!(names[2], "x 1");
        assert_eq!(names[3], "Worksheet");
        assert_eq!(names[4].chars().count(), 31);
    }

    #[test]
    fn multiple_sheets_get_unique_titles_and_roundtrip() {
        let a = vec![vec![Value::Str("a".into())]];
        let b = vec![vec![Value::Str("b".into())]];
        let bytes = write_sheets(&[("Same".to_string(), a), ("Same".to_string(), b)]).unwrap();
        let sheets = read_xlsx_sheets(&bytes).unwrap();
        assert_eq!(sheets.len(), 2);
        assert_eq!(sheets[0].0, "Same");
        assert_eq!(sheets[1].0, "Same 1");
        assert_eq!(sheets[1].1[0][0], Value::Str("b".into()));
    }

    #[test]
    fn out_of_range_and_invalid_style_inputs_do_not_fail_or_wrap() {
        let spec = SheetSpec {
            title: "Edge".into(),
            grid: vec![vec![Value::Float(1.0)]],
            column_formats: vec![(65_537, "0.000".into()), (0, "0".into())],
            column_widths: vec![(16_385, 30.0), (1, 0.0), (2, -5.0)],
            freeze: Some((0, 2)),
            styles: Vec::new(),
            ..Default::default()
        };
        // Must succeed: no error from an out-of-grid column, and no wrap onto column A.
        let bytes = write_sheet_specs(&[spec]).unwrap();
        assert_eq!(read_xlsx(&bytes).unwrap()[0][0], Value::Int(1));
    }

    #[test]
    fn styles_keep_values_and_merge_with_column_formats() {
        use crate::style::{parse_range, CellStyle, HAlign};
        let spec = SheetSpec {
            title: "Styled".into(),
            grid: vec![
                vec![Value::Str("Price".into()), Value::Str("Note".into())],
                vec![Value::Float(1234.5), Value::Str("x".into())],
                vec![Value::Int(7)],
            ],
            column_formats: vec![(1, "#,##0.00".into())],
            column_widths: Vec::new(),
            freeze: None,
            styles: vec![
                (parse_range("A1:B1").unwrap(), CellStyle { bold: Some(true), fill_color: Some(0xFFFF00), ..Default::default() }),
                (parse_range("2").unwrap(), CellStyle { horizontal: Some(HAlign::Center), wrap_text: Some(true), ..Default::default() }),
                (parse_range("C3:E5").unwrap(), CellStyle { italic: Some(true), font_size: Some(14.0), ..Default::default() }),
            ],
            ..Default::default()
        };
        let bytes = write_sheet_specs(&[spec]).unwrap();
        let back = read_xlsx(&bytes).unwrap();
        assert_eq!(back[0][0], Value::Str("Price".into()));
        assert_eq!(back[1][0], Value::Float(1234.5));
        // XLSX stores numbers as floats, so an integer comes back as Float (documented deviation).
        assert_eq!(back[2][0], Value::Int(7));
    }

    #[test]
    fn formats_widths_and_freeze_do_not_change_values() {
        let spec = SheetSpec {
            title: "Styled".into(),
            grid: vec![
                vec![Value::Str("Price".into())],
                vec![Value::Float(1234.5)],
                vec![Value::Int(7)],
            ],
            column_formats: vec![(1, "#,##0.00".into())],
            column_widths: vec![(1, 20.0)],
            freeze: Some((2, 1)),
            styles: Vec::new(),
            ..Default::default()
        };
        let bytes = write_sheet_specs(&[spec]).unwrap();
        let grid = read_xlsx(&bytes).unwrap();
        assert_eq!(grid[1][0], Value::Float(1234.5));
        assert_eq!(grid[2][0], Value::Int(7));
    }
}
