//! `WithStyles`: cell and range styles. A later style merges into an earlier one attribute by
//! attribute, as PhpSpreadsheet's `applyFromArray` does, so a later `bold => false` still
//! overrides and an unset attribute keeps the earlier value.

use crate::column_ref::parse_cell;
use rust_xlsxwriter::{Color, Format, FormatAlign, FormatBorder};

/// Largest explicit range (cell count) that is styled in full, including empty cells, as PHP does.
/// Larger ranges are limited to the data area (see PORTING-RUST.md, deviation).
pub const FULL_RANGE_LIMIT: usize = 1_000_000;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum HAlign {
    Left,
    Center,
    Right,
}

/// Line style of a border, with PhpSpreadsheet's `borderStyle` names.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BorderLine {
    None,
    Thin,
    Medium,
    Thick,
    Double,
    Dotted,
    Dashed,
    Hair,
    MediumDashed,
    DashDot,
    MediumDashDot,
    DashDotDot,
    MediumDashDotDot,
    SlantDashDot,
}

impl BorderLine {
    /// The PhpSpreadsheet name (`thin`, `mediumDashed`, ...). `omit` is only for conditional styles.
    pub fn from_name(name: &str) -> Option<BorderLine> {
        Some(match name {
            "none" => BorderLine::None,
            "thin" => BorderLine::Thin,
            "medium" => BorderLine::Medium,
            "thick" => BorderLine::Thick,
            "double" => BorderLine::Double,
            "dotted" => BorderLine::Dotted,
            "dashed" => BorderLine::Dashed,
            "hair" => BorderLine::Hair,
            "mediumDashed" => BorderLine::MediumDashed,
            "dashDot" => BorderLine::DashDot,
            "mediumDashDot" => BorderLine::MediumDashDot,
            "dashDotDot" => BorderLine::DashDotDot,
            "mediumDashDotDot" => BorderLine::MediumDashDotDot,
            "slantDashDot" => BorderLine::SlantDashDot,
            _ => return None,
        })
    }

    fn to_format(self) -> FormatBorder {
        match self {
            BorderLine::None => FormatBorder::None,
            BorderLine::Thin => FormatBorder::Thin,
            BorderLine::Medium => FormatBorder::Medium,
            BorderLine::Thick => FormatBorder::Thick,
            BorderLine::Double => FormatBorder::Double,
            BorderLine::Dotted => FormatBorder::Dotted,
            BorderLine::Dashed => FormatBorder::Dashed,
            BorderLine::Hair => FormatBorder::Hair,
            BorderLine::MediumDashed => FormatBorder::MediumDashed,
            BorderLine::DashDot => FormatBorder::DashDot,
            BorderLine::MediumDashDot => FormatBorder::MediumDashDot,
            BorderLine::DashDotDot => FormatBorder::DashDotDot,
            BorderLine::MediumDashDotDot => FormatBorder::MediumDashDotDot,
            BorderLine::SlantDashDot => FormatBorder::SlantDashDot,
        }
    }
}

/// One border edge: line style and colour (`0xRRGGBB`). Each part is set on its own, as
/// PhpSpreadsheet's `Border::applyFromArray` does.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct Edge {
    pub line: Option<BorderLine>,
    pub color: Option<u32>,
}

impl Edge {
    fn merge(&mut self, later: &Edge) {
        if later.line.is_some() {
            self.line = later.line;
        }
        if later.color.is_some() {
            self.color = later.color;
        }
    }
}

fn merge_edge(slot: &mut Option<Edge>, later: Option<Edge>) {
    if let Some(later) = later {
        match slot {
            Some(edge) => edge.merge(&later),
            None => *slot = Some(later),
        }
    }
}

/// `WithStyles` borders, as PhpSpreadsheet's `borders` array. `all`, `outline` and `inside` are
/// shorthands; explicit sides win over them. `cell_sides` turns a spec into the four sides of one cell.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct BorderSpec {
    pub all: Option<Edge>,
    pub outline: Option<Edge>,
    pub inside: Option<Edge>,
    pub top: Option<Edge>,
    pub right: Option<Edge>,
    pub bottom: Option<Edge>,
    pub left: Option<Edge>,
    pub horizontal: Option<Edge>,
    pub vertical: Option<Edge>,
}

impl BorderSpec {
    fn merge(&mut self, later: &BorderSpec) {
        merge_edge(&mut self.all, later.all);
        merge_edge(&mut self.outline, later.outline);
        merge_edge(&mut self.inside, later.inside);
        merge_edge(&mut self.top, later.top);
        merge_edge(&mut self.right, later.right);
        merge_edge(&mut self.bottom, later.bottom);
        merge_edge(&mut self.left, later.left);
        merge_edge(&mut self.horizontal, later.horizontal);
        merge_edge(&mut self.vertical, later.vertical);
    }

    /// The four sides one cell gets from this spec. `bounds` is the styled range (1-based, inclusive)
    /// and `(row, col)` the cell. An outer side uses its own edge (or the outline value); an inner side
    /// uses `horizontal` (top/bottom) or `vertical` (left/right). Returned as a spec with only those four sides set.
    pub fn cell_sides(&self, bounds: (usize, usize, usize, usize), row: usize, col: usize) -> BorderSpec {
        let (r1, c1, r2, c2) = bounds;
        let outline = self.outline.or(self.all);
        let inside = self.inside.or(self.all);
        let horizontal = self.horizontal.or(inside);
        let vertical = self.vertical.or(inside);
        BorderSpec {
            top: if row == r1 { self.top.or(outline) } else { horizontal },
            bottom: if row == r2 { self.bottom.or(outline) } else { horizontal },
            left: if col == c1 { self.left.or(outline) } else { vertical },
            right: if col == c2 { self.right.or(outline) } else { vertical },
            ..Default::default()
        }
    }
}

/// The attributes supported: font (bold, italic, size, colour), solid fill colour, horizontal alignment,
/// wrap text, number format and borders. `None` means "not set by this style".
#[derive(Debug, Clone, Default, PartialEq)]
pub struct CellStyle {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub font_size: Option<f64>,
    /// `0xRRGGBB`.
    pub font_color: Option<u32>,
    /// Solid background colour, `0xRRGGBB`.
    pub fill_color: Option<u32>,
    pub horizontal: Option<HAlign>,
    pub wrap_text: Option<bool>,
    /// Number format code, as PhpSpreadsheet's `numberFormat.formatCode`.
    pub number_format: Option<String>,
    pub borders: BorderSpec,
}

impl CellStyle {
    /// This style for one cell: `bounds` is the styled range and `(row, col)` the cell (see `BorderSpec::cell_sides`).
    /// Merge the result into a cell with `merge`; `apply` expects a style that went through this.
    pub fn for_cell(&self, bounds: (usize, usize, usize, usize), row: usize, col: usize) -> CellStyle {
        CellStyle { borders: self.borders.cell_sides(bounds, row, col), ..self.clone() }
    }

    /// Applies `later` on top of `self`: every attribute `later` sets replaces this one.
    pub fn merge(&mut self, later: &CellStyle) {
        if later.bold.is_some() {
            self.bold = later.bold;
        }
        if later.italic.is_some() {
            self.italic = later.italic;
        }
        if later.font_size.is_some() {
            self.font_size = later.font_size;
        }
        if later.font_color.is_some() {
            self.font_color = later.font_color;
        }
        if later.fill_color.is_some() {
            self.fill_color = later.fill_color;
        }
        if later.horizontal.is_some() {
            self.horizontal = later.horizontal;
        }
        if later.wrap_text.is_some() {
            self.wrap_text = later.wrap_text;
        }
        if later.number_format.is_some() {
            self.number_format = later.number_format.clone();
        }
        self.borders.merge(&later.borders);
    }

    /// Adds this style's attributes to `format`.
    pub fn apply(&self, mut format: Format) -> Format {
        if self.bold == Some(true) {
            format = format.set_bold();
        }
        if self.italic == Some(true) {
            format = format.set_italic();
        }
        if let Some(size) = self.font_size {
            format = format.set_font_size(size);
        }
        if let Some(rgb) = self.font_color {
            format = format.set_font_color(Color::RGB(rgb));
        }
        if let Some(rgb) = self.fill_color {
            format = format.set_background_color(Color::RGB(rgb));
        }
        if let Some(h) = self.horizontal {
            format = format.set_align(match h {
                HAlign::Left => FormatAlign::Left,
                HAlign::Center => FormatAlign::Center,
                HAlign::Right => FormatAlign::Right,
            });
        }
        if self.wrap_text == Some(true) {
            format = format.set_text_wrap();
        }
        if let Some(code) = &self.number_format {
            format = format.set_num_format(code.as_str());
        }
        let b = &self.borders;
        if let Some(edge) = b.top {
            if let Some(line) = edge.line {
                format = format.set_border_top(line.to_format());
            }
            if let Some(rgb) = edge.color {
                format = format.set_border_top_color(Color::RGB(rgb));
            }
        }
        if let Some(edge) = b.right {
            if let Some(line) = edge.line {
                format = format.set_border_right(line.to_format());
            }
            if let Some(rgb) = edge.color {
                format = format.set_border_right_color(Color::RGB(rgb));
            }
        }
        if let Some(edge) = b.bottom {
            if let Some(line) = edge.line {
                format = format.set_border_bottom(line.to_format());
            }
            if let Some(rgb) = edge.color {
                format = format.set_border_bottom_color(Color::RGB(rgb));
            }
        }
        if let Some(edge) = b.left {
            if let Some(line) = edge.line {
                format = format.set_border_left(line.to_format());
            }
            if let Some(rgb) = edge.color {
                format = format.set_border_left_color(Color::RGB(rgb));
            }
        }
        format
    }
}

/// Parses an RGB colour as PhpSpreadsheet accepts it: 6 hex digits (`FF0000`) or 8 (`FFFF0000`,
/// where the leading alpha byte is ignored).
pub fn parse_rgb(text: &str) -> Option<u32> {
    let t = text.trim();
    // `get` (not slicing): a multi-byte character in the input must not panic.
    let digits = match t.len() {
        6 => t,
        8 => t.get(2..)?,
        _ => return None,
    };
    if !digits.chars().all(|c| c.is_ascii_hexdigit()) {
        return None;
    }
    u32::from_str_radix(digits, 16).ok()
}

/// A `WithStyles` key: a cell (`"A1"`), a range (`"A1:B2"`) or a whole row (`3`).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum StyleRange {
    /// Inclusive 1-based rectangle: `(first row, first col, last row, last col)`.
    Cells(usize, usize, usize, usize),
    /// A whole row, styled from column A to its last used column (PHP `getHighestColumn`).
    Row(usize),
}

/// Parses `"A1"`, `"A1:B2"` (order is normalised) or a row number.
pub fn parse_range(spec: &str) -> Option<StyleRange> {
    let t = spec.trim();
    if !t.is_empty() && t.chars().all(|c| c.is_ascii_digit()) {
        let row: usize = t.parse().ok()?;
        return (1..=1_048_576).contains(&row).then_some(StyleRange::Row(row));
    }
    let mut parts = t.split(':');
    let (r1, c1) = parse_cell(parts.next()?)?;
    let (r2, c2) = match parts.next() {
        Some(second) => parse_cell(second)?,
        None => (r1, c1),
    };
    if parts.next().is_some() {
        return None;
    }
    Some(StyleRange::Cells(r1.min(r2), c1.min(c2), r1.max(r2), c1.max(c2)))
}

impl StyleRange {
    /// Outer bounds `(first row, first col, last row, last col)`, used for outline borders.
    /// `row_last_col` gives the last used column of a row (for `Row`).
    pub fn bounds(&self, row_last_col: impl Fn(usize) -> usize) -> (usize, usize, usize, usize) {
        match *self {
            StyleRange::Row(r) => (r, 1, r, row_last_col(r).max(1)),
            StyleRange::Cells(r1, c1, r2, c2) => (r1, c1, r2, c2),
        }
    }

    /// Cells (1-based) this range covers. `grid_rows`/`data_width` describe the data area;
    /// `row_last_col` gives the last used column of a row (0 when the row is empty).
    pub fn cells(
        &self,
        grid_rows: usize,
        data_width: usize,
        row_last_col: impl Fn(usize) -> usize,
    ) -> Vec<(usize, usize)> {
        match *self {
            StyleRange::Row(r) => {
                let last = row_last_col(r).max(1);
                (1..=last).map(|c| (r, c)).collect()
            }
            StyleRange::Cells(r1, c1, r2, c2) => {
                let count = (r2 - r1 + 1).saturating_mul(c2 - c1 + 1);
                // Small explicit ranges are styled in full; large ones are limited to the data area.
                let (rows_hi, cols_hi) = if count <= FULL_RANGE_LIMIT {
                    (r2, c2)
                } else {
                    (r2.min(grid_rows), c2.min(data_width))
                };
                let mut out = Vec::new();
                for r in r1..=rows_hi {
                    for c in c1..=cols_hi {
                        out.push((r, c));
                    }
                }
                out
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn rgb_with_multibyte_input_is_none_not_a_panic() {
        // "€" is 3 bytes: byte slicing at 2 used to panic.
        assert_eq!(parse_rgb("€ABCDE"), None);
        assert_eq!(parse_rgb("é12345"), None);
    }


    #[test]
    fn rgb_accepts_six_or_eight_digits() {
        assert_eq!(parse_rgb("FF0000"), Some(0xFF0000));
        assert_eq!(parse_rgb("FFFF0000"), Some(0xFF0000));
        assert_eq!(parse_rgb("GG0000"), None);
        assert_eq!(parse_rgb("FFF"), None);
    }

    #[test]
    fn ranges_parse_cells_rows_and_reversed_ranges() {
        assert_eq!(parse_range("B2"), Some(StyleRange::Cells(2, 2, 2, 2)));
        assert_eq!(parse_range("$B$3:A1"), Some(StyleRange::Cells(1, 1, 3, 2)));
        assert_eq!(parse_range("4"), Some(StyleRange::Row(4)));
        assert_eq!(parse_range("A1:B2:C3"), None);
        assert_eq!(parse_range("0"), None);
    }

    #[test]
    fn border_shorthands_resolve_like_phpspreadsheet() {
        let thin = Some(Edge { line: Some(BorderLine::Thin), color: None });
        let dashed = Some(Edge { line: Some(BorderLine::Dashed), color: None });
        let double = Some(Edge { line: Some(BorderLine::Double), color: None });
        let spec = BorderSpec { all: thin, inside: dashed, ..Default::default() };
        let bounds = (1, 1, 3, 3);
        // Corner: outer sides from allBorders, nothing inside.
        let corner = spec.cell_sides(bounds, 1, 1);
        assert_eq!((corner.top, corner.left), (thin, thin));
        assert_eq!((corner.bottom, corner.right), (dashed, dashed)); // inner sides of the corner use `inside`
        // Centre: every side is inner, so `inside` wins.
        let centre = spec.cell_sides(bounds, 2, 2);
        assert_eq!((centre.top, centre.right, centre.bottom, centre.left), (dashed, dashed, dashed, dashed));
        // An explicit side beats the shorthand for that side only.
        let with_top = BorderSpec { top: double, ..spec };
        assert_eq!(with_top.cell_sides(bounds, 1, 2).top, double);
        assert_eq!(with_top.cell_sides(bounds, 1, 2).left, dashed);
    }

    #[test]
    fn number_format_and_borders_merge_per_attribute() {
        let mut a = CellStyle { number_format: Some("0.00".into()), ..Default::default() };
        a.merge(&CellStyle { borders: BorderSpec { top: Some(Edge { line: Some(BorderLine::Thin), color: None }), ..Default::default() }, ..Default::default() });
        a.merge(&CellStyle { borders: BorderSpec { top: Some(Edge { line: None, color: Some(0xFF0000) }), ..Default::default() }, ..Default::default() });
        assert_eq!(a.number_format.as_deref(), Some("0.00"));
        // A later style that only sets the colour keeps the earlier line.
        assert_eq!(a.borders.top, Some(Edge { line: Some(BorderLine::Thin), color: Some(0xFF0000) }));
    }

    #[test]
    fn later_style_overrides_only_what_it_sets() {
        let mut a = CellStyle { bold: Some(true), font_size: Some(12.0), ..Default::default() };
        a.merge(&CellStyle { bold: Some(false), italic: Some(true), ..Default::default() });
        assert_eq!(a.bold, Some(false));
        assert_eq!(a.italic, Some(true));
        assert_eq!(a.font_size, Some(12.0));
    }
}
