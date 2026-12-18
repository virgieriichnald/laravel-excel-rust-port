//! Phase 1 port of the core of maatwebsite/excel 4.x.
//!
//! Scope: value model, heading-row slug formatter, typed columns (text, number,
//! decimal, percentage, boolean), row reading with start/limit/empty-row rules,
//! CSV and XLSX read/write, and the export/import events. Behaviour is checked against
//! PHP 8.3 + maatwebsite/excel 4.x; see PORTING-RUST.md for the status and deviations.

pub mod chart;
pub mod colour;
pub mod drawing;
pub mod column;
pub mod column_ref;
pub mod csv_io;
pub mod dates;
pub mod export;
pub mod heading;
pub mod html_colours;
pub mod html_export;
pub mod html_import;
pub mod ods_export;
pub mod import;
pub mod model_import;
pub mod rich_import;
pub mod rich_text;
pub mod row;
pub mod style;
pub mod translit;
pub mod validation;
pub mod value;
pub mod xls_escher;
pub mod xls_export;
pub mod xls_styles;
mod xls_formula;
mod xls_functions;
pub mod xls_links;
pub mod xlsx_io;
pub mod ods_import;

pub use column::{Column, ColumnKind};
pub use heading::slug_heading;
pub use row::{ReadOptions, Row};
pub use value::Value;
