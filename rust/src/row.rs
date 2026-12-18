use crate::column::{Column, ColumnKind, LinkRead};
use crate::heading::format_heading;
use crate::value::Value;
use crate::rich_import::RichMap;
use crate::rich_import::escape_text;
use crate::xlsx_io::LinkMap;

/// The per-sheet data a `Hyperlink` or `RichText` column reads beyond the cell value.
#[derive(Debug, Clone, Default)]
pub struct SheetCells {
    pub links: LinkMap,
    /// HTML of the rich text cells (`(row, col)`, 1-based), as `RichTextReader::toHtml` gives it.
    pub rich: RichMap,
}
use std::collections::BTreeMap;

/// Options mirroring `WithHeadingRow`, `WithStartRow`, `WithLimit`, `SkipsEmptyRows`.
#[derive(Debug, Clone)]
pub struct ReadOptions {
    /// 1-based heading row. `None` (or 0) means no heading (positional keys).
    pub heading_row: Option<usize>,
    /// 1-based first data row. Defaults to heading + 1, or 1 without a heading.
    pub start_row: Option<usize>,
    /// Maximum number of data rows (`WithLimit`).
    pub limit: Option<usize>,
    /// `SkipsEmptyRows`: drop rows whose cells are all empty.
    pub skip_empty_rows: bool,
    /// `HeadingRowFormatter::extend()`: replaces the default slug formatter.
    /// Receives the raw heading text and its 0-based column index.
    pub heading_formatter: Option<fn(&str, usize) -> String>,
}

impl Default for ReadOptions {
    fn default() -> Self {
        ReadOptions {
            heading_row: Some(1),
            start_row: None,
            limit: None,
            skip_empty_rows: false,
            heading_formatter: None,
        }
    }
}

impl ReadOptions {
    /// Row number of the first data row (1-based), as in `HeadingRowExtractor::determineStartRow`.
    pub fn first_data_row(&self) -> usize {
        match self.start_row {
            Some(s) => s,
            None => self
                .heading_row
                .filter(|h| *h >= 1)
                .map(|h| h.saturating_add(1))
                .unwrap_or(1),
        }
    }

    /// Last data row (inclusive), as in `EndRowFinder::find`: start - 1 + limit.
    pub fn last_data_row(&self, highest_row: usize) -> usize {
        match self.limit {
            Some(l) => {
                let end = self.first_data_row().saturating_sub(1).saturating_add(l);
                end.min(highest_row)
            }
            None => highest_row,
        }
    }
}

/// A row read from a sheet.
///
/// `cells` mirrors `Row::toArray()` in PHP: keyed by formatted heading (last
/// duplicate wins), with cells beyond the heading row keyed `0, 1, ...`.
/// `values` and `headings` keep the positional data so column definitions can
/// use `ColumnCollection`'s rule instead (first duplicate heading wins).
#[derive(Debug, Clone, PartialEq)]
pub struct Row {
    /// 1-based worksheet row number.
    pub number: usize,
    pub cells: BTreeMap<String, Value>,
    values: Vec<Value>,
    headings: Vec<String>,
}

/// Formats every heading once (`HeadingRowFormatter` runs once per sheet in PHP).
pub fn format_headings(headings: &[String], formatter: Option<fn(&str, usize) -> String>) -> Vec<String> {
    headings
        .iter()
        .enumerate()
        .map(|(i, h)| match formatter {
            Some(f) => f(h, i),
            None => format_heading(h, i),
        })
        .collect()
}

/// PHP `$cells[] = $value`: one more than the largest integer key already present (or 0).
/// Heading keys that are integers (for example a heading named "0") are therefore never overwritten.
fn next_append_key(cells: &BTreeMap<String, Value>) -> String {
    let max = cells
        .keys()
        .filter_map(|k| k.parse::<i64>().ok())
        .max()
        .unwrap_or(-1);
    (max + 1).max(0).to_string()
}

impl Row {
    /// Builds a row from raw cell values (index 0 = column A).
    /// `headings` are the raw heading texts; keys are formatted with `format_heading`.
    pub fn from_raw(number: usize, raw: &[Value], headings: Option<&[String]>) -> Self {
        Self::from_raw_with(number, raw, headings, None)
    }

    /// Like `from_raw`, with a custom heading formatter (`ReadOptions::heading_formatter`).
    pub fn from_raw_with(
        number: usize,
        raw: &[Value],
        headings: Option<&[String]>,
        formatter: Option<fn(&str, usize) -> String>,
    ) -> Self {
        let keys = headings.map(|h| format_headings(h, formatter));
        Self::from_keys(number, raw, keys.as_deref())
    }

    /// Builds a row from raw values and already formatted heading keys (see `format_headings`).
    /// Read loops format the heading row once and call this per data row.
    pub fn from_keys(number: usize, raw: &[Value], keys: Option<&[String]>) -> Self {
        let mut cells = BTreeMap::new();
        for (i, v) in raw.iter().enumerate() {
            let key = match keys {
                Some(k) if i < k.len() => k[i].clone(),
                Some(_) => next_append_key(&cells),
                None => i.to_string(),
            };
            cells.insert(key, v.clone());
        }
        Row {
            number,
            cells,
            values: raw.to_vec(),
            headings: keys.map(|k| k.to_vec()).unwrap_or_default(),
        }
    }

    /// `Row::isEmpty`: true when every cell is `Null` or `''`.
    ///
    /// Cells beyond the heading row go to `next_append_key`, not a fixed counter.
    pub fn is_empty(&self) -> bool {
        self.values.iter().all(Value::is_empty)
    }

    /// Positional read for imports without a heading row: the n-th column reads the
    /// n-th cell (0-based), as `ColumnCollection::makeFrom` does for positional keys.
    pub fn read_positional(&self, columns: &[Column]) -> BTreeMap<String, Value> {
        self.read_positional_linked(columns, &SheetCells::default())
    }

    /// `read_positional` with the sheet's hyperlinks, which `Hyperlink` columns read as URL or tooltip.
    pub fn read_positional_linked(&self, columns: &[Column], cells: &SheetCells) -> BTreeMap<String, Value> {
        let mut out = BTreeMap::new();
        for (i, col) in columns.iter().enumerate() {
            out.insert(col.key.clone(), col.from_cell(&self.cell_for(col, i, cells)));
        }
        out
    }

    /// The raw value a column reads from physical column `index`: the cell's value, or for a
    /// `Hyperlink` column reading `url`/`tooltip` the link's text (empty when the cell has no link).
    fn cell_for(&self, col: &Column, index: usize, cells: &SheetCells) -> Value {
        match col.kind {
            ColumnKind::Hyperlink { read } if read != LinkRead::Value => {
                let (url, tooltip) = cells.links.get(&(self.number, index + 1)).cloned().unwrap_or_default();
                Value::Str(if read == LinkRead::Url { url } else { tooltip })
            }
            // Laravel's RichText::read: the cell's HTML, or the escaped plain value (`htmlspecialchars`).
            ColumnKind::RichText => Value::Str(match cells.rich.get(&(self.number, index + 1)) {
                Some(html) => html.clone(),
                None => escape_text(&self.values.get(index).cloned().unwrap_or(Value::Null).to_text()),
            }),
            _ => self.values.get(index).cloned().unwrap_or(Value::Null),
        }
    }

    /// Applies column definitions the way `Sheet::toArrayWithColumns` does: each
    /// column matches the FIRST cell whose formatted heading equals `heading_key`,
    /// and writes the converted value under the output `key`. Missing headings yield `Null`.
    pub fn read_with_columns(&self, columns: &[Column]) -> BTreeMap<String, Value> {
        self.read_with_columns_linked(columns, &SheetCells::default())
    }

    /// `read_with_columns` with the sheet's hyperlinks (see `read_positional_linked`).
    pub fn read_with_columns_linked(&self, columns: &[Column], cells: &SheetCells) -> BTreeMap<String, Value> {
        let mut out = BTreeMap::new();
        for col in columns {
            // Unmatched columns are null without conversion (PHP `unmatchedKeys`).
            let value = match self.headings.iter().position(|h| *h == col.heading_key) {
                Some(i) => col.from_cell(&self.cell_for(col, i, cells)),
                None => Value::Null,
            };
            out.insert(col.key.clone(), value);
        }
        out
    }
}

/// Reads rows from a 2-D grid (rows of raw cell values), applying `ReadOptions`.
/// `grid[0]` is worksheet row 1.
pub fn read_rows(grid: &[Vec<Value>], opts: &ReadOptions) -> Vec<Row> {
    // Heading rows are 1-based; 0 is treated as "no heading row".
    let headings: Option<Vec<String>> = opts.heading_row.filter(|h| *h >= 1).and_then(|h| {
        grid.get(h - 1).map(|r| r.iter().map(|v| v.to_text()).collect())
    });
    // Formatted once here, not once per data row.
    let keys = headings.as_ref().map(|h| format_headings(h, opts.heading_formatter));
    let first = opts.first_data_row();
    let last = opts.last_data_row(grid.len());

    let mut out = Vec::new();
    if first == 0 || first > last {
        return out;
    }
    for number in first..=last {
        let raw = &grid[number - 1];
        let row = Row::from_keys(number, raw, keys.as_deref());
        if opts.skip_empty_rows && row.is_empty() {
            continue;
        }
        out.push(row);
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    fn s(v: &str) -> Value {
        Value::Str(v.to_string())
    }

    #[test]
    fn heading_keys_and_limit() {
        let grid = vec![
            vec![s("Full Name"), s("Age")],
            vec![s("Ann"), Value::Int(30)],
            vec![s("Bob"), Value::Int(40)],
            vec![s("Cy"), Value::Int(50)],
        ];
        let opts = ReadOptions {
            limit: Some(2),
            ..Default::default()
        };
        let rows = read_rows(&grid, &opts);
        assert_eq!(rows.len(), 2);
        assert_eq!(rows[0].cells.get("full_name"), Some(&s("Ann")));
        assert_eq!(rows[1].number, 3);
    }

    #[test]
    fn skip_empty_rows() {
        let grid = vec![vec![s("A")], vec![Value::Null], vec![s("")], vec![s("x")]];
        let opts = ReadOptions {
            skip_empty_rows: true,
            ..Default::default()
        };
        let rows = read_rows(&grid, &opts);
        assert_eq!(rows.len(), 1);
        assert_eq!(rows[0].number, 4);
    }

    #[test]
    fn zero_and_false_are_not_empty() {
        let row = Row::from_raw(2, &[Value::Int(0), Value::Bool(false)], None);
        assert!(!row.is_empty());
    }

    #[test]
    fn extra_cells_get_sequential_keys() {
        let headings = vec!["Name".to_string()];
        let row = Row::from_raw(2, &[s("Ann"), Value::Int(30), Value::Int(40)], Some(&headings));
        assert_eq!(row.cells.get("name"), Some(&s("Ann")));
        assert_eq!(row.cells.get("0"), Some(&Value::Int(30)));
        assert_eq!(row.cells.get("1"), Some(&Value::Int(40)));
    }

    #[test]
    fn extra_cells_do_not_overwrite_integer_heading_keys() {
        // An empty heading becomes key "0"; the extra cell must take the next free integer.
        let headings = vec![String::new(), "Name".to_string()];
        let raw = vec![s("a"), s("b"), s("c")];
        let row = Row::from_raw(1, &raw, Some(&headings));
        assert_eq!(row.cells.get("0"), Some(&s("a")));
        assert_eq!(row.cells.get("name"), Some(&s("b")));
        assert_eq!(row.cells.get("1"), Some(&s("c")));
        assert_eq!(row.cells.len(), 3);
    }

    #[test]
    fn heading_formatter_runs_once_per_sheet_not_per_row() {
        use std::sync::atomic::{AtomicUsize, Ordering};
        static CALLS: AtomicUsize = AtomicUsize::new(0);
        fn counting(text: &str, _i: usize) -> String {
            CALLS.fetch_add(1, Ordering::SeqCst);
            text.to_lowercase()
        }
        let grid = vec![vec![s("A"), s("B")], vec![s("1"), s("2")], vec![s("3"), s("4")], vec![s("5"), s("6")]];
        let opts = ReadOptions { heading_formatter: Some(counting), ..Default::default() };
        let rows = read_rows(&grid, &opts);
        assert_eq!(rows.len(), 3);
        assert_eq!(rows[2].cells.get("b"), Some(&s("6")));
        assert_eq!(CALLS.load(Ordering::SeqCst), 2);
    }

    #[test]
    fn custom_heading_formatter_replaces_slug() {
        fn upper(text: &str, _i: usize) -> String {
            text.to_uppercase()
        }
        let grid = vec![vec![s("Full Name")], vec![s("Ann")]];
        let opts = ReadOptions {
            heading_formatter: Some(upper),
            ..Default::default()
        };
        let rows = read_rows(&grid, &opts);
        assert_eq!(rows[0].cells.get("FULL NAME"), Some(&s("Ann")));
    }

    #[test]
    fn columns_use_first_duplicate_heading() {
        use crate::column::ColumnKind;
        let headings = vec!["Name".to_string(), "Name".to_string()];
        let row = Row::from_raw(2, &[s("A"), s("B")], Some(&headings));
        let cols = vec![Column::make("Name", ColumnKind::Text)];
        assert_eq!(row.read_with_columns(&cols).get("name"), Some(&s("A")));
    }
}
