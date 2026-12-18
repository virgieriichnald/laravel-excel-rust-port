//! Import orchestration, mirroring `Reader::read`/`toArray` + `Sheet::import`/`toArray`
//! for a single sheet.
//!
//! Supported concerns: `WithHeadingRow` (via `ReadOptions`), `WithStartRow`, `WithLimit`,
//! `SkipsEmptyRows` (+ `isEmptyWhen`), `WithColumns`, `WithMapping`, and a simplified
//! `WithValidation` (a rule closure) with `SkipsOnFailure` (`skip_on_failure`).

use crate::column::Column;
use crate::csv_io;
use crate::export::Format;
use crate::row::{read_rows, ReadOptions, SheetCells};
use crate::rich_import::{self, RichMap};
use crate::validation;
use crate::value::Value;
use crate::xlsx_io::{self, CellLink, XlsxIoError};
use std::collections::BTreeMap;

/// One imported row: its 1-based worksheet number and cells keyed as PHP would key them.
#[derive(Debug, Clone, PartialEq)]
pub struct ImportedRow {
    pub number: usize,
    pub cells: BTreeMap<String, Value>,
}

#[derive(Debug)]
#[non_exhaustive]
pub enum ImportError {
    /// A row failed validation and `skip_on_failure` is false (PHP `ValidationException`).
    Validation { row: usize, message: String },
    /// A sheet key from `import_workbook` matched no sheet in the file.
    SheetNotFound(String),
    /// Reading this file format is not ported yet.
    FormatNotSupported(&'static str),
    /// `ToModel::persist` failed; the message is the error it returned.
    Persist(String),
    /// `WithValidation` names a rule this port does not implement (Laravel rejects unknown rules).
    UnsupportedRule(String),
    Csv(csv::Error),
    Xlsx(XlsxIoError),
    /// The ODS file could not be read (not a zip, no `content.xml`, or malformed XML).
    Ods(String),
}

/// Which sheet an import reads: by 0-based index or by name (`WithMultipleSheets` keys).
#[derive(Debug, Clone, PartialEq)]
pub enum SheetKey {
    Index(usize),
    Name(String),
}

impl From<csv::Error> for ImportError {
    fn from(e: csv::Error) -> Self {
        ImportError::Csv(e)
    }
}

impl From<XlsxIoError> for ImportError {
    fn from(e: XlsxIoError) -> Self {
        ImportError::Xlsx(e)
    }
}

/// An import definition. Defaults match a plain `ToArray` import with a heading row.
pub trait Import {
    /// `config/excel.php` csv block for reading. Auto-detects the delimiter, as the PHP
    /// imports default (`delimiter => null`, `test_auto_detect => true`).
    fn csv_options(&self) -> csv_io::CsvOptions {
        csv_io::CsvOptions {
            auto_detect: true,
            ..csv_io::CsvOptions::default()
        }
    }

    /// Heading row, start row, limit and skip-empty settings. Without a heading row (`WithHeadingRow`),
    /// columns are positional, and rows are keyed by position, as in Laravel.
    fn options(&self) -> ReadOptions {
        ReadOptions { heading_row: None, ..ReadOptions::default() }
    }

    /// `WithColumns`: read through typed columns instead of raw heading keys.
    fn columns(&self) -> Option<Vec<Column>> {
        None
    }

    /// `SkipsEmptyRows::isEmptyWhen`: drop a row after it is read, before mapping.
    fn is_empty_when(&self, _row: &BTreeMap<String, Value>) -> bool {
        false
    }

    /// `WithMapping::map()`: transform each row after reading.
    fn map(&self, row: BTreeMap<String, Value>) -> BTreeMap<String, Value> {
        row
    }

    /// `WithValidation::rules()`: Laravel-style rules per attribute, e.g. `("qty", "required|integer")`.
    /// Checked before `validate()`.
    fn rules(&self) -> Vec<(String, String)> {
        Vec::new()
    }

    /// Custom check (`WithValidation` with a closure). Return `Err(message)` to reject a row.
    fn validate(&self, _row: &BTreeMap<String, Value>) -> Result<(), String> {
        Ok(())
    }

    /// `SkipsOnFailure`: when true, rejected rows are dropped instead of failing the import.
    fn skip_on_failure(&self) -> bool {
        false
    }

    /// `WithChunkReading::chunkSize()`: read the data rows in windows of this many rows.
    /// The result is identical to an unchunked read; this only bounds how much is read at once.
    fn chunk_size(&self) -> Option<usize> {
        None
    }

    /// `SkipsUnknownSheets`: a missing sheet yields no rows instead of `SheetNotFound`.
    fn skips_unknown_sheets(&self) -> bool {
        false
    }
}

/// The reads of a sheet: one whole read when unchunked (`None`), or one read per window of `chunk` rows
/// (`Some(first sheet row)`). Each window reuses the same heading row, so headings still apply.
fn read_windows(grid: &[Vec<Value>], opts: &ReadOptions, chunk: Option<usize>) -> Vec<(Option<usize>, ReadOptions)> {
    let Some(step) = chunk.filter(|c| *c >= 1) else {
        return vec![(None, opts.clone())];
    };
    let first = opts.first_data_row();
    let last = opts.last_data_row(grid.len());
    let mut out = Vec::new();
    if first == 0 || first > last {
        return out;
    }
    let mut start = first;
    while start <= last {
        // saturating: a huge chunk size must not overflow the window end.
        let end = start.saturating_add(step - 1).min(last);
        let mut window = opts.clone();
        window.start_row = Some(start);
        window.limit = Some(end - start + 1);
        out.push((Some(start), window));
        start = end + 1;
    }
    out
}

/// Reads a file's bytes in the given format and returns the rows that pass the import.
pub fn import_bytes(
    format: Format,
    bytes: &[u8],
    import: &dyn Import,
) -> Result<Vec<ImportedRow>, ImportError> {
    match format {
        Format::Csv => import_grid(&csv_io::read_csv_with(bytes, import.csv_options())?, import),
        // The whole document is one sheet (PhpSpreadsheet's HTML reader loads every table into sheet 0).
        Format::Ods => {
            let sheets = crate::ods_import::read_ods_sheets(bytes).map_err(|e| ImportError::Ods(e.0))?;
            let Some((_, grid)) = sheets.first() else {
                return Err(ImportError::Ods("workbook has no sheets".into()));
            };
            import_grid(grid, import)
        }
        Format::Pdf => Err(ImportError::FormatNotSupported("pdf")),
        // The first sheet of an XLS file (BIFF8); hyperlinks and rich text are not read from XLS.
        Format::Xls => {
            let sheets = xlsx_io::read_xls_sheets(bytes)?;
            let Some((_, grid)) = sheets.first() else {
                return Err(XlsxIoError::Read("workbook has no sheets".into()).into());
            };
            import_grid(grid, import)
        }
        Format::Html => import_grid(&crate::html_import::read_html_grid(&String::from_utf8_lossy(bytes)), import),
        // The first sheet, with its hyperlinks (for `Hyperlink` columns reading the URL or tooltip).
        Format::Xlsx => {
            let (sheets, links) = xlsx_io::read_xlsx_sheets_with_links(bytes)?;
            let Some((_, grid)) = sheets.first() else {
                return Err(XlsxIoError::Read("workbook has no sheets".into()).into());
            };
            let rich = if wants_rich(import) {
                match rich_import::read_xlsx_rich_html(bytes)?.into_iter().next() {
                    Some(sheet) => sheet?,
                    None => RichMap::new(),
                }
            } else {
                RichMap::new()
            };
            let cells = SheetCells { links: xlsx_io::link_map(&links[0]), rich };
            import_grid_with_links(grid, &cells, import)
        }
    }
}

/// Same as `import_bytes` but for an already-read grid (`grid[0]` = worksheet row 1).
pub fn import_grid(grid: &[Vec<Value>], import: &dyn Import) -> Result<Vec<ImportedRow>, ImportError> {
    import_grid_with_links(grid, &SheetCells::default(), import)
}

/// `import_grid` with the sheet's hyperlinks, which `Hyperlink` columns reading `url`/`tooltip` use.
pub fn import_grid_with_links(
    grid: &[Vec<Value>],
    cells: &SheetCells,
    import: &dyn Import,
) -> Result<Vec<ImportedRow>, ImportError> {
    import_sheet(grid, cells, import, 0, &mut |_| {})
}

/// Reads one sheet and reports its events: `BeforeSheet`/`AfterSheet` around an unchunked read, or
/// around each chunk followed by `AfterChunk(first sheet row)` when the import chunks (as PHP's
/// `ReadChunk` does, with no sheet events outside the chunks).
fn import_sheet(
    grid: &[Vec<Value>],
    cells: &SheetCells,
    import: &dyn Import,
    slot: usize,
    on_event: &mut dyn FnMut(ImportEvent),
) -> Result<Vec<ImportedRow>, ImportError> {
    let opts = import.options();
    let columns = import.columns();
    let rules = import.rules();
    if let Some(rule) = validation::unsupported_rule(&rules) {
        return Err(ImportError::UnsupportedRule(rule));
    }
    let mut out = Vec::new();

    for (chunk_start, window) in read_windows(grid, &opts, import.chunk_size()) {
        on_event(ImportEvent::BeforeSheet(slot));
        for raw in read_rows(grid, &window) {
            let cells = match &columns {
                // Without a heading row, columns are positional; with one, they match by heading.
                Some(cols) if opts.heading_row.filter(|h| *h >= 1).is_none() => raw.read_positional_linked(cols, cells),
                Some(cols) => raw.read_with_columns_linked(cols, cells),
                None => raw.cells.clone(),
            };
            if import.is_empty_when(&cells) {
                continue;
            }
            let cells = import.map(cells);
            let checked = validation::validate(&rules, &cells).and_then(|()| import.validate(&cells));
            match checked {
                Ok(()) => out.push(ImportedRow {
                    number: raw.number,
                    cells,
                }),
                Err(message) => {
                    if import.skip_on_failure() {
                        continue;
                    }
                    return Err(ImportError::Validation {
                        row: raw.number,
                        message,
                    });
                }
            }
        }
        on_event(ImportEvent::AfterSheet(slot));
        if let Some(start) = chunk_start {
            on_event(ImportEvent::AfterChunk(start));
        }
    }
    Ok(out)
}

/// Imports several sheets from one workbook. Each `(key, import)` reads the sheet it names.
/// CSV has one sheet only, so only `SheetKey::Index(0)` is valid for CSV input.
/// Lifecycle events of an import, as Laravel-Excel raises them: `BeforeImport`, then
/// `BeforeSheet`/`AfterSheet` for each sheet that is read, then `AfterImport`. The sheet index is the
/// position in the `imports` slice. Unknown sheets that are skipped raise no events.
///
/// A chunked import (`WithChunkReading`) raises `BeforeSheet`/`AfterSheet` around each chunk, then
/// `AfterChunk` with the chunk's first sheet row. A failure raises `ImportFailed` with the error text
/// (not for chunked imports, which PHP reports only through queued jobs).
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ImportEvent {
    BeforeImport,
    BeforeSheet(usize),
    AfterSheet(usize),
    AfterChunk(usize),
    /// `AfterBatch`: a model batch was persisted; the payload is its first sheet row.
    AfterBatch(usize),
    AfterImport,
    ImportFailed(String),
}

pub fn import_workbook(
    format: Format,
    bytes: &[u8],
    imports: &[(SheetKey, &dyn Import)],
) -> Result<Vec<Vec<ImportedRow>>, ImportError> {
    import_workbook_with_events(format, bytes, imports, &mut |_| {})
}

/// Like `import_workbook`, reporting each lifecycle event to `on_event`.
/// Whether an import has a `RichText` column, which needs the workbook's rich text.
fn wants_rich(import: &dyn Import) -> bool {
    import
        .columns()
        .is_some_and(|cols| cols.iter().any(|c| matches!(c.kind, crate::column::ColumnKind::RichText)))
}

pub fn import_workbook_with_events(
    format: Format,
    bytes: &[u8],
    imports: &[(SheetKey, &dyn Import)],
    on_event: &mut dyn FnMut(ImportEvent),
) -> Result<Vec<Vec<ImportedRow>>, ImportError> {
    let result = read_workbook(format, bytes, imports, on_event);
    if let Err(e) = &result {
        if !imports.iter().any(|(_, import)| import.chunk_size().is_some()) {
            on_event(ImportEvent::ImportFailed(format!("{e:?}")));
        }
    }
    result
}

fn read_workbook(
    format: Format,
    bytes: &[u8],
    imports: &[(SheetKey, &dyn Import)],
    on_event: &mut dyn FnMut(ImportEvent),
) -> Result<Vec<Vec<ImportedRow>>, ImportError> {
    let (sheets, sheet_links): (xlsx_io::Sheets, Vec<Vec<CellLink>>) = match format {
        Format::Csv => {
            let opts = imports.first().map(|(_, i)| i.csv_options()).unwrap_or_default();
            (vec![(String::new(), csv_io::read_csv_with(bytes, opts)?)], vec![Vec::new()])
        }
        Format::Html => (vec![(String::new(), crate::html_import::read_html_grid(&String::from_utf8_lossy(bytes)))], vec![Vec::new()]),
        Format::Ods => {
            let sheets = crate::ods_import::read_ods_sheets(bytes).map_err(|e| ImportError::Ods(e.0))?;
            let links = sheets.iter().map(|_| Vec::new()).collect();
            (sheets, links)
        }
        Format::Pdf => return Err(ImportError::FormatNotSupported("pdf")),
        Format::Xls => {
            let sheets = xlsx_io::read_xls_sheets(bytes)?;
            let mut links = crate::xls_links::read_xls_links(bytes)?;
            links.resize_with(sheets.len(), Vec::new);
            (sheets, links)
        }
        Format::Xlsx => xlsx_io::read_xlsx_sheets_with_links(bytes)?,
    };

    // Check every import's rules before reading any sheet's rows, so an unsupported
    // rule is reported even when an earlier import would fail on data.
    for (_, import) in imports {
        if let Some(rule) = validation::unsupported_rule(&import.rules()) {
            return Err(ImportError::UnsupportedRule(rule));
        }
    }

    // Rich text is read from the workbook parts only when a column needs it (calamine gives plain text).
    let rich_sheets: Vec<Result<RichMap, XlsxIoError>> = match format {
        Format::Xlsx if imports.iter().any(|(_, i)| wants_rich(*i)) => rich_import::read_xlsx_rich_html(bytes)?,
        _ => Vec::new(),
    };

    on_event(ImportEvent::BeforeImport);
    let mut results = Vec::new();
    for (slot, (key, import)) in imports.iter().enumerate() {
        let position = match key {
            SheetKey::Index(i) => (*i < sheets.len()).then_some(*i),
            // Sheet names are matched case-insensitively (PhpSpreadsheet getSheetByName, unverified).
            SheetKey::Name(n) => sheets.iter().position(|(name, _)| name.eq_ignore_ascii_case(n)),
        };
        let Some(index) = position else {
            if import.skips_unknown_sheets() {
                results.push(Vec::new());
                continue;
            }
            return Err(ImportError::SheetNotFound(match key {
                SheetKey::Index(i) => format!("index {}", i),
                SheetKey::Name(n) => n.clone(),
            }));
        };
        let grid = &sheets[index].1;
        let rich = match rich_sheets.get(index) {
            Some(Ok(map)) => map.clone(),
            Some(Err(e)) => return Err(XlsxIoError::Read(format!("{e:?}")).into()),
            None => RichMap::new(),
        };
        let cells = SheetCells { links: xlsx_io::link_map(&sheet_links[index]), rich };
        results.push(import_sheet(grid, &cells, *import, slot, on_event)?);
    }
    on_event(ImportEvent::AfterImport);
    Ok(results)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::column::ColumnKind;

    fn s(v: &str) -> Value {
        Value::Str(v.to_string())
    }

    fn sample_grid() -> Vec<Vec<Value>> {
        vec![
            vec![s("Full Name"), s("Qty")],
            vec![s("Ann"), Value::Int(3)],
            vec![Value::Null, Value::Null],
            vec![s("Bob"), s("-1")],
        ]
    }

    struct Plain;
    impl Import for Plain {
        fn options(&self) -> ReadOptions {
            ReadOptions {
                skip_empty_rows: true,
                ..Default::default()
            }
        }
    }

    #[test]
    fn html_import_reads_the_document_as_one_sheet() {
        // PhpSpreadsheet's HTML reader loads every table into sheet 0; row numbers follow the grid.
        let html = b"<html><body><table><tr><td>Ann</td><td>3</td></tr><tr><td>Bob</td><td>7</td></tr></table></body></html>";
        struct NoHeading;
        impl Import for NoHeading {
            fn options(&self) -> ReadOptions {
                ReadOptions { heading_row: None, ..Default::default() }
            }
        }
        let rows = import_bytes(Format::Html, html, &NoHeading).unwrap();
        assert_eq!(rows.len(), 2);
        assert_eq!(rows[0].number, 1);
        assert!(rows[0].cells.values().any(|v| *v == Value::Str("Ann".into())), "{:?}", rows[0]);
        assert!(rows[1].cells.values().any(|v| *v == Value::Str("7".into())), "{:?}", rows[1]);
    }

    #[test]
    fn hyperlink_columns_read_value_url_or_tooltip() {
        use crate::column::{ColumnKind, LinkRead};
        use crate::xlsx_io::{link_map, CellLink};
        struct Links;
        impl Import for Links {
            fn options(&self) -> ReadOptions {
                ReadOptions { heading_row: Some(1), ..Default::default() }
            }
            fn columns(&self) -> Option<Vec<Column>> {
                Some(vec![
                    Column::make("Site", ColumnKind::Hyperlink { read: LinkRead::Value }),
                    Column::make("Link", ColumnKind::Hyperlink { read: LinkRead::Url }),
                    Column::make("Tip", ColumnKind::Hyperlink { read: LinkRead::Tooltip }),
                ])
            }
        }
        let grid = vec![
            vec![s("Site"), s("Link"), s("Tip")],
            vec![s("shown"), s("cell"), s("cell")],
            vec![Value::Null, s("other"), s("")],
        ];
        let links = link_map(&[
            CellLink { row: 2, col: 2, url: "https://a.test".into(), tooltip: "Alpha".into() },
            CellLink { row: 2, col: 3, url: "https://b.test".into(), tooltip: "Beta".into() },
            // Row 3 has a URL, so it is not an empty row (the default skips rows whose read cells are all empty).
            CellLink { row: 3, col: 2, url: "https://c.test".into(), tooltip: String::new() },
        ]);
        let rows = import_grid_with_links(&grid, &SheetCells { links, ..Default::default() }, &Links).unwrap();
        assert_eq!(rows[0].cells["site"], s("shown"));
        assert_eq!(rows[0].cells["link"], s("https://a.test"));
        assert_eq!(rows[0].cells["tip"], s("Beta"));
        // Excel row 3: a null value, a URL but no tooltip link. The tooltip reads as empty text.
        assert_eq!(rows[1].cells["site"], Value::Null);
        assert_eq!(rows[1].cells["link"], s("https://c.test"));
        assert_eq!(rows[1].cells["tip"], s(""));
    }

    #[test]
    fn heading_keys_and_skip_empty() {
        let rows = import_grid(&sample_grid(), &Plain).unwrap();
        assert_eq!(rows.len(), 2);
        assert_eq!(rows[0].cells.get("full_name"), Some(&s("Ann")));
        assert_eq!(rows[1].number, 4);
    }

    struct Strict;
    impl Import for Strict {
        fn options(&self) -> ReadOptions {
            ReadOptions::default()
        }
        fn validate(&self, row: &BTreeMap<String, Value>) -> Result<(), String> {
            match row.get("qty") {
                Some(Value::Str(q)) if q.starts_with('-') => Err("negative".into()),
                _ => Ok(()),
            }
        }
    }

    #[test]
    fn validation_failure_is_an_error_with_row_number() {
        match import_grid(&sample_grid(), &Strict) {
            Err(ImportError::Validation { row, message }) => {
                assert_eq!(row, 4);
                assert_eq!(message, "negative");
            }
            other => panic!("expected validation error, got {:?}", other),
        }
    }

    struct Skipping;
    impl Import for Skipping {
        fn options(&self) -> ReadOptions {
            ReadOptions {
                skip_empty_rows: true,
                ..Default::default()
            }
        }
        fn validate(&self, row: &BTreeMap<String, Value>) -> Result<(), String> {
            Strict.validate(row)
        }
        fn skip_on_failure(&self) -> bool {
            true
        }
    }

    #[test]
    fn skip_on_failure_drops_the_row() {
        // Ann passes, the blank row is skipped as empty, Bob (qty "-1") is dropped by validation.
        let rows = import_grid(&sample_grid(), &Skipping).unwrap();
        assert_eq!(rows.len(), 1);
        assert_eq!(rows[0].cells.get("full_name"), Some(&s("Ann")));
    }

    struct Mapped;
    impl Import for Mapped {
        fn options(&self) -> ReadOptions {
            ReadOptions {
                skip_empty_rows: true,
                ..Default::default()
            }
        }
        fn map(&self, mut row: BTreeMap<String, Value>) -> BTreeMap<String, Value> {
            row.insert("extra".into(), Value::Bool(true));
            row
        }
    }

    #[test]
    fn mapping_adds_keys() {
        let rows = import_grid(&sample_grid(), &Mapped).unwrap();
        assert_eq!(rows[0].cells.get("extra"), Some(&Value::Bool(true)));
    }

    struct Typed;
    impl Import for Typed {
        fn options(&self) -> ReadOptions {
            ReadOptions::default()
        }
        fn columns(&self) -> Option<Vec<Column>> {
            Some(vec![
                Column::make("Full Name", ColumnKind::Text),
                Column::make("Qty", ColumnKind::Number),
                Column::make("Missing", ColumnKind::Text),
            ])
        }
    }

    struct Positional;
    impl Import for Positional {
        fn options(&self) -> ReadOptions {
            ReadOptions {
                heading_row: None,
                ..Default::default()
            }
        }
        fn columns(&self) -> Option<Vec<Column>> {
            Some(vec![
                Column::make("Name", ColumnKind::Text),
                Column::make("Qty", ColumnKind::Number),
            ])
        }
    }

    struct RuleBased;
    impl Import for RuleBased {
        fn options(&self) -> ReadOptions {
            ReadOptions {
                skip_empty_rows: true,
                ..Default::default()
            }
        }
        fn rules(&self) -> Vec<(String, String)> {
            vec![("qty".into(), "required|numeric|min:1".into())]
        }
    }

    #[test]
    fn rules_run_before_custom_validate() {
        match import_grid(&sample_grid(), &RuleBased) {
            Err(ImportError::Validation { row, message }) => {
                assert_eq!(row, 4);
                assert_eq!(message, "The qty field must be at least 1.");
            }
            other => panic!("expected rule failure, got {:?}", other),
        }
    }

    struct Workbook;
    impl Import for Workbook {
        fn options(&self) -> ReadOptions {
            ReadOptions {
                skip_empty_rows: true,
                ..Default::default()
            }
        }
    }

    #[test]
    fn import_workbook_selects_sheets_by_key() {
        use crate::export::{export_workbook, Export, Format};
        struct A;
        impl Export for A {
            fn headings(&self) -> Option<Vec<String>> {
                Some(vec!["Full Name".into()])
            }
            fn rows(&self) -> Vec<Vec<Value>> {
                vec![vec![Value::Str("Ann".into())]]
            }
            fn title(&self) -> Option<String> {
                Some("People".into())
            }
        }
        struct B;
        impl Export for B {
            fn headings(&self) -> Option<Vec<String>> {
                Some(vec!["Code".into()])
            }
            fn rows(&self) -> Vec<Vec<Value>> {
                vec![vec![Value::Str("X1".into())]]
            }
            fn title(&self) -> Option<String> {
                Some("Codes".into())
            }
        }
        let bytes = export_workbook(&[&A, &B], Format::Xlsx).unwrap();
        let out = import_workbook(
            Format::Xlsx,
            &bytes,
            &[
                (SheetKey::Name("Codes".into()), &Workbook as &dyn Import),
                (SheetKey::Index(0), &Workbook as &dyn Import),
            ],
        )
        .unwrap();
        assert_eq!(out[0][0].cells.get("code"), Some(&s("X1")));
        assert_eq!(out[1][0].cells.get("full_name"), Some(&s("Ann")));

        let missing = import_workbook(
            Format::Xlsx,
            &bytes,
            &[(SheetKey::Name("Nope".into()), &Workbook as &dyn Import)],
        );
        assert!(matches!(missing, Err(ImportError::SheetNotFound(_))));
    }

    struct Chunked(usize);
    impl Import for Chunked {
        fn options(&self) -> ReadOptions {
            ReadOptions {
                skip_empty_rows: true,
                limit: Some(7),
                ..Default::default()
            }
        }
        fn chunk_size(&self) -> Option<usize> {
            Some(self.0)
        }
    }

    struct Unchunked;
    impl Import for Unchunked {
        fn options(&self) -> ReadOptions {
            Chunked(0).options()
        }
    }

    #[test]
    fn chunked_read_matches_unchunked_read() {
        let mut grid = vec![vec![s("Qty")]];
        for i in 0..12 {
            if i % 4 == 2 {
                grid.push(vec![Value::Null]);
            } else {
                grid.push(vec![Value::Int(i)]);
            }
        }
        let whole = import_grid(&grid, &Unchunked).unwrap();
        for step in [1, 2, 3, 5, 100, usize::MAX, usize::MAX - 1] {
            let chunked = import_grid(&grid, &Chunked(step)).unwrap();
            assert_eq!(chunked, whole, "chunk size {}", step);
        }
    }

    struct SkipUnknown;
    impl Import for SkipUnknown {
        fn skips_unknown_sheets(&self) -> bool {
            true
        }
    }

    #[test]
    fn import_events_match_laravel_order() {
        // Sequences recorded from Laravel-Excel 4.x (PHP 8.3) by WithEvents listeners.
        use ImportEvent::*;
        use crate::export::Export;
        let csv = b"Name,Qty\nAnn,3\n";
        let mut seen = Vec::new();
        import_workbook_with_events(Format::Csv, csv, &[(SheetKey::Index(0), &Plain)], &mut |e| seen.push(e)).unwrap();
        assert_eq!(seen, vec![BeforeImport, BeforeSheet(0), AfterSheet(0), AfterImport]);

        // Two sheets from an XLSX written by Rust (the same layout PHP read in its multi-sheet probe).
        struct Sheet;
        impl Export for Sheet {
            fn rows(&self) -> Vec<Vec<Value>> {
                vec![vec![Value::Str("a".into()), Value::Int(1)]]
            }
        }
        let book = crate::export::export_workbook(&[&Sheet, &Sheet], Format::Xlsx).unwrap();
        let mut multi = Vec::new();
        import_workbook_with_events(
            Format::Xlsx,
            &book,
            &[(SheetKey::Index(0), &Plain), (SheetKey::Index(1), &Plain)],
            &mut |e| multi.push(e),
        )
        .unwrap();
        assert_eq!(
            multi,
            vec![BeforeImport, BeforeSheet(0), AfterSheet(0), BeforeSheet(1), AfterSheet(1), AfterImport]
        );
    }

    #[test]
    fn chunked_import_events_match_laravel_order() {
        // Recorded from Laravel-Excel 4.x (PHP 8.3): 6 sheet rows, no heading row, chunk size 2.
        use ImportEvent::*;
        struct Chunks;
        impl Import for Chunks {
            fn options(&self) -> ReadOptions {
                // No heading row, as in the PHP probe (no WithHeadingRow).
                ReadOptions {
                    heading_row: None,
                    skip_empty_rows: true,
                    ..Default::default()
                }
            }
            fn chunk_size(&self) -> Option<usize> {
                Some(2)
            }
        }
        let csv = b"a,1\nb,2\nc,3\nd,4\ne,5\nf,6\n";
        let mut seen = Vec::new();
        import_workbook_with_events(Format::Csv, csv, &[(SheetKey::Index(0), &Chunks)], &mut |e| seen.push(e)).unwrap();
        assert_eq!(
            seen,
            vec![
                BeforeImport,
                BeforeSheet(0),
                AfterSheet(0),
                AfterChunk(1),
                BeforeSheet(0),
                AfterSheet(0),
                AfterChunk(3),
                BeforeSheet(0),
                AfterSheet(0),
                AfterChunk(5),
                AfterImport,
            ]
        );

        // With a heading row (row 1), the chunks start at sheet rows 2, 4 and 6 (PHP probe, same data).
        struct Headed;
        impl Import for Headed {
            fn options(&self) -> ReadOptions {
                ReadOptions {
                    heading_row: Some(1),
                    skip_empty_rows: true,
                    ..Default::default()
                }
            }
            fn chunk_size(&self) -> Option<usize> {
                Some(2)
            }
        }
        let mut headed = Vec::new();
        import_workbook_with_events(Format::Csv, csv, &[(SheetKey::Index(0), &Headed)], &mut |e| headed.push(e)).unwrap();
        let chunk_starts: Vec<&ImportEvent> = headed.iter().filter(|e| matches!(e, AfterChunk(_))).collect();
        assert_eq!(chunk_starts, vec![&AfterChunk(2), &AfterChunk(4), &AfterChunk(6)]);
    }

    #[test]
    fn failed_import_raises_import_failed_unless_chunked() {
        use ImportEvent::*;
        let garbage = b"not a spreadsheet";
        let mut plain = Vec::new();
        let result = import_workbook_with_events(Format::Xlsx, garbage, &[(SheetKey::Index(0), &Plain)], &mut |e| plain.push(e));
        assert!(result.is_err());
        assert_eq!(plain.len(), 1);
        assert!(matches!(&plain[0], ImportFailed(message) if !message.is_empty()));

        struct Chunks;
        impl Import for Chunks {
            fn chunk_size(&self) -> Option<usize> {
                Some(2)
            }
        }
        let mut chunked = Vec::new();
        let result = import_workbook_with_events(Format::Xlsx, garbage, &[(SheetKey::Index(0), &Chunks)], &mut |e| chunked.push(e));
        assert!(result.is_err());
        assert!(chunked.is_empty());
    }

    #[test]
    fn unknown_sheet_is_skipped_when_requested() {
        use crate::export::{export_workbook, Export, Format};
        struct One;
        impl Export for One {
            fn rows(&self) -> Vec<Vec<Value>> {
                vec![vec![Value::Int(1)]]
            }
        }
        let bytes = export_workbook(&[&One], Format::Xlsx).unwrap();
        let out = import_workbook(
            Format::Xlsx,
            &bytes,
            &[(SheetKey::Name("Gone".into()), &SkipUnknown as &dyn Import)],
        )
        .unwrap();
        assert_eq!(out, vec![Vec::<ImportedRow>::new()]);
    }

    struct DateRule;
    impl Import for DateRule {
        fn rules(&self) -> Vec<(String, String)> {
            vec![("when".into(), "required|date".into())]
        }
    }

    #[test]
    fn unsupported_rule_fails_before_any_row_is_read() {
        let grid = vec![vec![s("when")], vec![s("2026-01-01")]];
        match import_grid(&grid, &DateRule) {
            Err(ImportError::UnsupportedRule(r)) => assert_eq!(r, "date"),
            other => panic!("expected UnsupportedRule, got {:?}", other.map(|r| r.len())),
        }
    }

    #[test]
    fn columns_without_heading_row_are_positional() {
        let grid = vec![vec![s("Ann"), s("3")]];
        let rows = import_grid(&grid, &Positional).unwrap();
        assert_eq!(rows[0].cells.get("name"), Some(&s("Ann")));
        assert_eq!(rows[0].cells.get("qty"), Some(&Value::Int(3)));
    }

    #[test]
    fn columns_read_by_heading_and_cast() {
        let rows = import_grid(&sample_grid(), &Typed).unwrap();
        assert_eq!(rows[0].cells.get("full_name"), Some(&s("Ann")));
        assert_eq!(rows[0].cells.get("qty"), Some(&Value::Int(3)));
        assert_eq!(rows[0].cells.get("missing"), Some(&Value::Null));
    }
}
