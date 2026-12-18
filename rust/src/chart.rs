//! Charts (`WithCharts`): a chart placed on the sheet, with series that read cell ranges of the same sheet.
//! Only XLSX writes charts (PhpSpreadsheet's HTML and CSV writers leave them out too).

use crate::export::ExportError;

/// The chart types a Laravel export usually uses (PhpSpreadsheet's `DataSeries::TYPE_*` with grouping).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ChartKind {
    /// Vertical clustered bars (`barChart` with `barDir="col"`).
    Column,
    /// Vertical stacked bars.
    ColumnStacked,
    /// Horizontal clustered bars (`barDir="bar"`).
    Bar,
    Line,
    Area,
    Pie,
    Doughnut,
    /// Scatter with markers (`scatterChart`). The series' categories are the X values.
    Scatter,
    /// Filled radar (`radarChart`).
    Radar,
}

/// Where the legend is drawn. `Chart::legend == None` draws no legend.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum LegendPosition {
    Top,
    Bottom,
    Left,
    Right,
    TopRight,
}

/// One series: `values` and `categories` are cell ranges of the chart's own sheet (`"B2:B5"` or `"$B$2"`).
#[derive(Debug, Clone, PartialEq)]
pub struct ChartSeries {
    /// Literal series name. `None` leaves the series unnamed.
    pub name: Option<String>,
    /// Category labels (x axis). `None` uses 1, 2, 3 ... as PhpSpreadsheet does without categories.
    pub categories: Option<String>,
    pub values: String,
}

/// A chart on the sheet. The position is the top-left cell plus an offset in pixels, and the size is
/// `width` x `height` pixels. PhpSpreadsheet uses a bottom-right cell instead (see PORTING-RUST.md §42).
#[derive(Debug, Clone, PartialEq)]
pub struct Chart {
    pub name: String,
    pub kind: ChartKind,
    pub title: Option<String>,
    pub x_axis_title: Option<String>,
    pub y_axis_title: Option<String>,
    pub legend: Option<LegendPosition>,
    pub series: Vec<ChartSeries>,
    pub top_left: String,
    pub offset_x: u32,
    pub offset_y: u32,
    pub width: u32,
    pub height: u32,
    /// The bottom-right cell and its offsets in pixels (`setBottomRightPosition`). When set, the size is
    /// the distance between the two corners, and `width` and `height` are not used (§56).
    pub bottom_right: Option<(String, u32, u32)>,
}

impl Chart {
    /// A chart with no title, no legend, and rust_xlsxwriter's default size of 480 x 288 pixels.
    pub fn new(name: impl Into<String>, kind: ChartKind, top_left: impl Into<String>) -> Chart {
        Chart {
            name: name.into(),
            kind,
            title: None,
            x_axis_title: None,
            y_axis_title: None,
            legend: None,
            series: Vec::new(),
            top_left: top_left.into(),
            offset_x: 0,
            offset_y: 0,
            width: 480,
            height: 288,
            bottom_right: None,
        }
    }

    /// Ends the chart at `cell`, with PhpSpreadsheet's default offset of 10 pixels in each direction.
    pub fn with_bottom_right(self, cell: impl Into<String>) -> Chart {
        self.with_bottom_right_offset(cell, 10, 10)
    }

    /// Ends the chart at `cell`, offset by `(x, y)` pixels inside that cell.
    pub fn with_bottom_right_offset(mut self, cell: impl Into<String>, x: u32, y: u32) -> Chart {
        self.bottom_right = Some((cell.into(), x, y));
        self
    }
}

/// A cell range on the sheet, 1-based and inclusive.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CellRange {
    pub first_row: usize,
    pub first_col: usize,
    pub last_row: usize,
    pub last_col: usize,
}

/// `"B2"` or `"B2:C5"` (with optional `$`) as a range; the corners are put in order.
pub fn parse_range(text: &str) -> Option<CellRange> {
    let (a, b) = match text.split_once(':') {
        Some((a, b)) => (a, b),
        None => (text, text),
    };
    let (r1, c1) = crate::column_ref::parse_cell(a)?;
    let (r2, c2) = crate::column_ref::parse_cell(b)?;
    Some(CellRange {
        first_row: r1.min(r2),
        first_col: c1.min(c2),
        last_row: r1.max(r2),
        last_col: c1.max(c2),
    })
}

/// A chart with its ranges and position parsed, ready for the writer.
#[derive(Debug, Clone, PartialEq)]
pub struct ResolvedChart {
    pub name: String,
    pub kind: ChartKind,
    pub title: Option<String>,
    pub x_axis_title: Option<String>,
    pub y_axis_title: Option<String>,
    pub legend: Option<LegendPosition>,
    pub series: Vec<ResolvedSeries>,
    /// 1-based row and column of the top-left cell.
    pub row: usize,
    pub col: usize,
    pub offset_x: u32,
    pub offset_y: u32,
    pub width: u32,
    pub height: u32,
    /// 1-based row and column of the bottom-right cell, with its offsets in pixels.
    pub bottom_right: Option<(usize, usize, u32, u32)>,
}

#[derive(Debug, Clone, PartialEq)]
pub struct ResolvedSeries {
    pub name: Option<String>,
    pub categories: Option<CellRange>,
    pub values: CellRange,
}

/// Parses the ranges and the position of a chart; a bad one is an error, as PhpSpreadsheet would fail to write it.
pub fn resolve(chart: &Chart) -> Result<ResolvedChart, ExportError> {
    let (row, col) = crate::column_ref::parse_cell(&chart.top_left)
        .ok_or_else(|| ExportError::InvalidChartPosition(chart.top_left.clone()))?;
    let bottom_right = match &chart.bottom_right {
        Some((cell, x, y)) => {
            let (r, c) = crate::column_ref::parse_cell(cell).ok_or_else(|| ExportError::InvalidChartPosition(cell.clone()))?;
            Some((r, c, *x, *y))
        }
        None => None,
    };
    let mut series = Vec::with_capacity(chart.series.len());
    for s in &chart.series {
        let values = parse_range(&s.values).ok_or_else(|| ExportError::InvalidChartRange(s.values.clone()))?;
        let categories = match &s.categories {
            Some(c) => Some(parse_range(c).ok_or_else(|| ExportError::InvalidChartRange(c.clone()))?),
            None => None,
        };
        series.push(ResolvedSeries { name: s.name.clone(), categories, values });
    }
    Ok(ResolvedChart {
        name: chart.name.clone(),
        kind: chart.kind,
        title: chart.title.clone(),
        x_axis_title: chart.x_axis_title.clone(),
        y_axis_title: chart.y_axis_title.clone(),
        legend: chart.legend,
        series,
        row,
        col,
        offset_x: chart.offset_x,
        offset_y: chart.offset_y,
        width: chart.width,
        height: chart.height,
        bottom_right,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn bottom_right_cell_is_resolved_with_its_offsets() {
        let mut chart = Chart::new("c", ChartKind::Column, "E1").with_bottom_right("K16");
        chart.series = vec![ChartSeries { name: None, categories: None, values: "B1:B2".into() }];
        assert_eq!(resolve(&chart).unwrap().bottom_right, Some((16, 11, 10, 10)));
        let custom = Chart::new("c", ChartKind::Column, "E1").with_bottom_right_offset("K16", 3, 7);
        assert_eq!(resolve(&custom).unwrap().bottom_right, Some((16, 11, 3, 7)));
    }

    #[test]
    fn ranges_parse_as_cells_or_corners_in_any_order() {
        assert_eq!(parse_range("B2"), Some(CellRange { first_row: 2, first_col: 2, last_row: 2, last_col: 2 }));
        assert_eq!(parse_range("$C$5:$A$2"), Some(CellRange { first_row: 2, first_col: 1, last_row: 5, last_col: 3 }));
        assert_eq!(parse_range("B2:"), None);
        assert_eq!(parse_range("A0:B2"), None);
    }

    #[test]
    fn bad_positions_and_ranges_are_errors() {
        let mut chart = Chart::new("c", ChartKind::Column, "A0");
        chart.series = vec![ChartSeries { name: None, categories: None, values: "B2:B3".into() }];
        assert!(matches!(resolve(&chart), Err(ExportError::InvalidChartPosition(_))));

        chart.top_left = "A1".into();
        chart.series[0].values = "B2:".into();
        assert!(matches!(resolve(&chart), Err(ExportError::InvalidChartRange(_))));
    }
}
