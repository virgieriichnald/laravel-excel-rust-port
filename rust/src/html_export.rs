//! HTML export (`Excel::HTML`), the value and table structure of PhpSpreadsheet's `Writer\Html`.
//!
//! PhpSpreadsheet writes a full XHTML document with a stylesheet per cell style. This port writes
//! the document, one `<table>` per sheet, and each cell's text. The styling CSS is not reproduced.
//! Verified by reading the output back with PhpSpreadsheet's HTML reader (the reader Laravel-Excel
//! uses to import HTML): the cell values must match PHP's output.

use crate::value::Value;

/// Escapes text for an HTML text node. PhpSpreadsheet escapes `&`, `<` and `>` in cell text and
/// leaves quotes alone.
pub fn escape_text(text: &str) -> String {
    text.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;")
}

/// One cell: `<td>` with its text. Empty cells hold `&nbsp;`, a newline is `<br />`, a boolean
/// is `TRUE` or `FALSE` with `data-type="b"`, as PhpSpreadsheet writes them.
fn cell(value: &Value) -> String {
    match value {
        Value::Null => "<td>&nbsp;</td>".to_string(),
        Value::Bool(b) => {
            let text = if *b { "TRUE" } else { "FALSE" };
            format!("<td data-type=\"b\">{text}</td>")
        }
        other => {
            let text = other.to_text();
            if text.is_empty() {
                return "<td>&nbsp;</td>".to_string();
            }
            let body = escape_text(&text).replace('\n', "<br />\n");
            format!("<td>{body}</td>")
        }
    }
}

/// Writes the document for `sheets` (title, grid). A sheet with no cells still gets its table.
/// `list_sheets` adds PhpSpreadsheet's sheet list, which its writer adds only with `writeAllSheets`
/// (a `WithMultipleSheets` export); a single-sheet export has none.
pub fn write_html(sheets: &[(String, Vec<Vec<Value>>)], list_sheets: bool) -> String {
    let mut out = String::new();
    out.push_str("<!DOCTYPE html PUBLIC \"-//W3C//DTD XHTML 1.0 Strict//EN\" \"http://www.w3.org/TR/xhtml1/DTD/xhtml1-strict.dtd\">\n");
    out.push_str("<html xmlns=\"http://www.w3.org/1999/xhtml\">\n  <head>\n");
    out.push_str("      <meta http-equiv=\"Content-Type\" content=\"text/html; charset=utf-8\" />\n");
    out.push_str("      <meta name=\"generator\" content=\"laravel_excel_port\" />\n");
    out.push_str("      <title>Untitled Spreadsheet</title>\n  </head>\n\n  <body>\n");
    // PhpSpreadsheet lists the sheets first, then writes one `<div>` with a table per sheet.
    if list_sheets {
        out.push_str("<ul class=\"navigation\">\n");
        for (i, (title, _)) in sheets.iter().enumerate() {
            out.push_str(&format!("  <li class=\"sheet{i}\"><a href=\"#sheet{i}\">{}</a></li>\n", escape_text(title)));
        }
        out.push_str("</ul>\n");
    }
    for (i, (_, grid)) in sheets.iter().enumerate() {
        out.push_str(&format!("<div style='page: page{i}'>\n"));
        out.push_str(&format!("    <table id='sheet{i}' class='sheet{i} gridlines'>\n        <tbody>\n"));
        for (r, row) in grid.iter().enumerate() {
            out.push_str(&format!("          <tr class=\"row{r}\">\n"));
            for value in row {
                out.push_str("            ");
                out.push_str(&cell(value));
                out.push('\n');
            }
            out.push_str("          </tr>\n");
        }
        out.push_str("    </tbody></table>\n</div>\n");
    }
    out.push_str("  </body>\n</html>\n");
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn escapes_and_marks_empty_cells_and_booleans() {
        let html = write_html(&[("A & <B>".into(), vec![vec![Value::Str("x & <y>".into()), Value::Null, Value::Bool(true), Value::Str("l1\nl2".into())]])], false);
        assert!(html.contains("<td>x &amp; &lt;y&gt;</td>"));
        assert!(!html.contains("navigation"), "one sheet has no list");
        assert!(html.contains("<td>&nbsp;</td>"));
        assert!(html.contains("<td data-type=\"b\">TRUE</td>"));
        assert!(html.contains("<td>l1<br />\nl2</td>"));
    }
}
