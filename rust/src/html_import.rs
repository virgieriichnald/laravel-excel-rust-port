//! HTML import (`Excel::import` of an `.html` file), following PhpSpreadsheet's `Reader\Html`.
//!
//! PhpSpreadsheet loads the whole document into sheet 0: every table, list and block is walked in
//! document order, and each element moves a row or column cursor. This port walks a small DOM built
//! from the tokenizer shared with rich text, and applies the same handler order and cursor moves for
//! the elements that set values: `body`, `table`, `tr`, `td`/`th`, `br`, `hr`, `p`, `h1`–`h6`,
//! `ul`/`ol`/`li`, and the inline containers. Styles, images, comments, and merged-cell formatting
//! are not read; merged cells keep their value in the top-left cell, as in PhpSpreadsheet.
//!
//! Deviations: the parser repairs only what it needs (implicit `<p>`, `<li>`, `<td>`, `<tr>` closes
//! and stray end tags). libxml repairs more, so malformed markup can give different cursor moves.

use std::collections::BTreeMap;

use crate::rich_text::{php_trim, tokenize, Event};
use crate::value::Value;

/// A cell that PhpSpreadsheet writes: its text and the `data-type` attribute, if any.
#[derive(Debug, Clone, PartialEq)]
pub struct HtmlCell {
    pub text: String,
    pub data_type: Option<String>,
}

#[derive(Debug)]
enum Child {
    Text(String),
    Elem(Node),
}

#[derive(Debug)]
struct Node {
    name: String,
    attrs: Vec<(String, String)>,
    children: Vec<Child>,
}

impl Node {
    fn attr(&self, name: &str) -> Option<&str> {
        self.attrs.iter().find(|(k, _)| k == name).map(|(_, v)| v.as_str())
    }
}

/// Block elements that close an open `<p>` (libxml's implicit close).
const CLOSES_P: &[&str] = &["address", "blockquote", "div", "dl", "h1", "h2", "h3", "h4", "h5", "h6", "hr", "ol", "p", "pre", "table", "ul"];

/// Builds the DOM. Void elements close at once; an end tag closes its element and anything
/// opened inside it; an end tag with no open element is ignored.
fn build_tree(html: &str) -> Node {
    let mut stack: Vec<Node> = vec![Node { name: "#document".into(), attrs: Vec::new(), children: Vec::new() }];
    fn close_top(stack: &mut Vec<Node>) {
        if stack.len() > 1 {
            let done = stack.pop().unwrap();
            stack.last_mut().unwrap().children.push(Child::Elem(done));
        }
    }
    fn open_names(stack: &[Node]) -> Vec<&str> {
        stack.iter().skip(1).map(|n| n.name.as_str()).collect()
    }
    for event in tokenize(html) {
        match event {
            Event::Text(text) => stack.last_mut().unwrap().children.push(Child::Text(text)),
            Event::Start(name, attrs) => {
                // Implicit closes: a new block closes an open <p>; a new <li>, <tr>, <td> or <th>
                // closes the open one of the same kind, within its own list, row, or table.
                if CLOSES_P.contains(&name.as_str()) && stack.len() > 1 && stack.last().unwrap().name == "p" {
                    close_top(&mut stack);
                }
                if name == "li" {
                    if let Some(pos) = open_names(&stack).iter().rposition(|n| *n == "li" || *n == "ul" || *n == "ol") {
                        if open_names(&stack)[pos] == "li" {
                            while stack.len() > pos + 2 {
                                close_top(&mut stack);
                            }
                            close_top(&mut stack);
                        }
                    }
                }
                if name == "td" || name == "th" || name == "tr" {
                    let names = open_names(&stack);
                    if let Some(pos) = names.iter().rposition(|n| matches!(*n, "td" | "th" | "tr" | "table")) {
                        let kind = names[pos];
                        let closes = if name == "tr" { kind == "tr" || kind == "td" || kind == "th" } else { kind == "td" || kind == "th" };
                        if closes {
                            while stack.len() > pos + 2 {
                                close_top(&mut stack);
                            }
                            close_top(&mut stack);
                        }
                    }
                }
                let void = matches!(name.as_str(), "area" | "base" | "br" | "col" | "embed" | "hr" | "img" | "input" | "link" | "meta" | "param" | "source" | "track" | "wbr");
                if void {
                    stack.last_mut().unwrap().children.push(Child::Elem(Node { name, attrs, children: Vec::new() }));
                } else {
                    stack.push(Node { name, attrs, children: Vec::new() });
                }
            }
            Event::End(name) => {
                let names = open_names(&stack);
                if let Some(pos) = names.iter().rposition(|n| *n == name) {
                    while stack.len() > pos + 2 {
                        close_top(&mut stack);
                    }
                    close_top(&mut stack);
                }
            }
        }
    }
    while stack.len() > 1 {
        close_top(&mut stack);
    }
    stack.pop().unwrap()
}

/// Walks the DOM with PhpSpreadsheet's cursors. `row` and `col` are 1-based.
struct Walker {
    cells: BTreeMap<(usize, usize), HtmlCell>,
    row: usize,
    col: usize,
    cell: String,
    table_level: usize,
    /// Start column of each open table (PHP `nestedColumn`), innermost last.
    nested: Vec<usize>,
    current_col: usize,
    /// Rowspan ranges per column: rows (from, to) covered by a merged cell from above.
    rowspans: BTreeMap<usize, Vec<(usize, usize)>>,
}

fn php_truthy(s: &str) -> bool {
    !s.is_empty() && s != "0"
}

impl Walker {
    fn new() -> Self {
        Walker { cells: BTreeMap::new(), row: 0, col: 1, cell: String::new(), table_level: 0, nested: Vec::new(), current_col: 1, rowspans: BTreeMap::new() }
    }

    /// PhpSpreadsheet's `flushCell`: writes the pending text when it has non-blank content, then clears it.
    fn flush(&mut self, attrs: &[(String, String)]) {
        if !php_trim(&self.cell).is_empty() {
            let data_type = attrs.iter().find(|(k, _)| k == "data-type").map(|(_, v)| v.clone());
            self.cells.insert((self.row, self.col), HtmlCell { text: self.cell.clone(), data_type });
        }
        self.cell.clear();
    }

    fn covered(&self, col: usize, row: usize) -> bool {
        self.rowspans.get(&col).is_some_and(|ranges| ranges.iter().any(|(from, to)| *from <= row && row <= *to))
    }

    fn register_rowspan(&mut self, from: usize, to: usize, row_from: usize, row_to: usize) {
        for col in from..=to {
            self.rowspans.entry(col).or_default().push((row_from, row_to));
        }
    }

    fn children(&mut self, node: &Node) {
        for child in &node.children {
            match child {
                Child::Text(text) => {
                    // Whitespace runs become one space, the text is trimmed, and a lone non-breaking space is blank.
                    let collapsed = collapse_whitespace(php_trim(text));
                    let domtext = if collapsed == "\u{a0}" { String::new() } else { collapsed };
                    self.cell.push_str(&domtext);
                }
                Child::Elem(el) => self.element(el),
            }
        }
    }

    fn element(&mut self, el: &Node) {
        match el.name.as_str() {
            "body" => {
                self.row = 1;
                self.col = 1;
                self.cell.clear();
                self.table_level = 0;
                self.children(el);
            }
            // Head elements: `title` names the sheet in PhpSpreadsheet; nothing else here writes a value.
            "title" => {
                self.children(el);
                self.cell.clear();
            }
            "span" | "div" | "font" | "i" | "em" | "strong" | "b" => {
                // A `comment` class writes a cell comment, not a value.
                if el.attr("class") != Some("comment") {
                    self.children(el);
                }
            }
            "hr" => {
                // flush, two row moves, then the `br` handler moves one more.
                self.flush(&el.attrs);
                self.row += 2;
                self.br(el);
            }
            "br" => self.br(el),
            "a" => self.children(el),
            "h1" | "h2" | "h3" | "h4" | "h5" | "h6" | "ol" | "ul" | "p" => {
                if self.table_level > 0 {
                    if php_truthy(&self.cell) {
                        self.cell.push('\n');
                    }
                    self.children(el);
                } else {
                    if !self.cell.is_empty() {
                        self.flush(&el.attrs);
                        self.row += 1;
                    }
                    self.children(el);
                    self.flush(&el.attrs);
                    self.row += 1;
                    self.col = 1;
                }
            }
            "li" => {
                if self.table_level > 0 {
                    if php_truthy(&self.cell) {
                        self.cell.push('\n');
                    }
                    self.children(el);
                } else {
                    if !self.cell.is_empty() {
                        self.flush(&el.attrs);
                    }
                    self.row += 1;
                    self.children(el);
                    self.flush(&el.attrs);
                    self.col = 1;
                }
            }
            "img" => {}
            "table" => self.table(el),
            "col" => self.current_col += 1,
            "tr" => {
                self.col = *self.nested.last().unwrap_or(&1);
                self.cell.clear();
                self.children(el);
                self.row += 1;
            }
            "td" | "th" => self.cell_element(el),
            _ => self.children(el),
        }
    }

    /// `<br>` and `<hr>`: a newline inside a table, otherwise the cell is flushed and the row moves on.
    fn br(&mut self, el: &Node) {
        if self.table_level > 0 {
            self.cell.push('\n');
        } else {
            self.flush(&el.attrs);
            self.row += 1;
        }
    }

    fn table(&mut self, el: &Node) {
        self.current_col = 1;
        self.flush(&el.attrs);
        if self.table_level == 0 {
            self.col = 1;
        }
        self.table_level += 1;
        self.nested.push(self.col);
        self.col = *self.nested.last().unwrap();
        if self.table_level > 1 && self.row > 1 {
            self.row -= 1;
        }
        self.children(el);
        self.col = self.nested.pop().unwrap_or(1);
        self.table_level -= 1;
        if self.table_level > 1 {
            self.col += 1;
        } else {
            self.row += 1;
        }
    }

    fn cell_element(&mut self, el: &Node) {
        while self.covered(self.col, self.row) {
            self.col += 1;
        }
        self.children(el);
        self.flush(&el.attrs);
        // A span past the last Excel row or column stops there; an overflowing span is not a panic.
        let mut col_to = self.col;
        if let Some(n) = el.attr("colspan").and_then(leading_int) {
            if n > 1 {
                col_to = self.col.saturating_add(n - 1).min(crate::column_ref::MAX_COLUMN);
            }
        }
        let mut row_to = self.row;
        if let Some(n) = el.attr("rowspan").and_then(leading_int) {
            if n > 1 {
                row_to = self.row.saturating_add(n - 1).min(MAX_ROW);
            }
        }
        if self.row != row_to {
            let (from, to) = (self.col, col_to);
            self.register_rowspan(from, to, self.row, row_to);
            if self.col != col_to {
                self.col = col_to;
            }
        } else if self.col != col_to {
            self.col = col_to;
        }
        self.col += 1;
    }
}

/// PHP `preg_replace('/[\x09-\x0D\x20]+/', ' ', ...)`.
fn collapse_whitespace(s: &str) -> String {
    let mut out = String::new();
    let mut in_space = false;
    for c in s.chars() {
        if matches!(c, '\t'..='\r' | ' ') {
            if !in_space {
                out.push(' ');
            }
            in_space = true;
        } else {
            out.push(c);
            in_space = false;
        }
    }
    out
}

/// The leading integer of an attribute, as PHP's `(int)` cast reads it (`"3\""` is 3).
/// The last row of an Excel sheet (XFD1048576).
const MAX_ROW: usize = 1_048_576;

fn leading_int(s: &str) -> Option<usize> {
    let digits: String = s.trim_start().chars().take_while(|c| c.is_ascii_digit()).collect();
    digits.parse().ok()
}

/// The cells of the document as PhpSpreadsheet loads them into sheet 0, keyed by 1-based (row, col).
pub fn read_html_cells(html: &str) -> BTreeMap<(usize, usize), HtmlCell> {
    let doc = build_tree(html);
    let mut walker = Walker::new();
    // libxml adds an implicit `<body>` when there is none, and that body starts at row 1, as the
    // explicit one does. Text before the body is then cleared by it, as in PhpSpreadsheet.
    walker.row = 1;
    walker.children(&doc);
    walker.cells
}

/// The rows of the document as a grid (row 1 first, column A first). Missing cells are `Null`.
/// A cell with `data-type="b"` holding `TRUE` or `FALSE` (or `1`/`0`) is a boolean, as in
/// PhpSpreadsheet's `convertBoolean`; other cells are text.
pub fn read_html_grid(html: &str) -> Vec<Vec<Value>> {
    // Cells past the Excel grid are dropped: the grid is dense, so one far cell would allocate every row before it.
    let cells: BTreeMap<(usize, usize), _> = read_html_cells(html)
        .into_iter()
        .filter(|((r, c), _)| (1..=MAX_ROW).contains(r) && (1..=crate::column_ref::MAX_COLUMN).contains(c))
        .collect();
    let max_row = cells.keys().map(|k| k.0).max().unwrap_or(0);
    let max_col = cells.keys().map(|k| k.1).max().unwrap_or(0);
    let mut grid = vec![vec![Value::Null; max_col]; max_row];
    for ((r, c), cell) in cells {
        grid[r - 1][c - 1] = match cell.data_type.as_deref() {
            Some("b") => match cell.text.to_uppercase().as_str() {
                "TRUE" | "1" => Value::Bool(true),
                "FALSE" | "0" => Value::Bool(false),
                _ => Value::Str(cell.text),
            },
            _ => Value::Str(cell.text),
        };
    }
    grid
}

#[cfg(test)]
mod tests {
    use super::*;

    fn s(text: &str) -> Value {
        Value::Str(text.into())
    }

    /// Expected values are PhpSpreadsheet's `Reader\Html` output for the same markup.
    #[test]
    fn rows_cells_and_entities_match_phpspreadsheet() {
        let html = "<html><body><table><tr><td>x&lt;y&gt;</td><td>  spaced   out  </td><td>multi\nline text</td></tr>\
                    <tr><td></td><td>after empty</td></tr><tr><th>head</th><th>head2</th></tr></table></body></html>";
        let grid = read_html_grid(html);
        assert_eq!(grid[0], vec![s("x<y>"), s("spaced out"), s("multi line text")]);
        assert_eq!(grid[1], vec![Value::Null, s("after empty"), Value::Null]);
        assert_eq!(grid[2], vec![s("head"), s("head2"), Value::Null], "rows are padded to the widest row");
    }

    #[test]
    fn spans_and_rows_move_like_phpspreadsheet() {
        // colspan takes the next column, rowspan covers the cell below, and `<br>` in a cell is a newline.
        let html = "<table><tr><td colspan=2>wide</td><td>x</td></tr>\
                    <tr><td rowspan=2>tall</td><td>r1c2</td><td>r1c3</td></tr>\
                    <tr><td>r2c2</td><td>r2c3</td></tr>\
                    <tr><td>line1<br>line2</td></tr></table>";
        let grid = read_html_grid(html);
        assert_eq!(grid[0], vec![s("wide"), Value::Null, s("x")]);
        assert_eq!(grid[1], vec![s("tall"), s("r1c2"), s("r1c3")]);
        assert_eq!(grid[2], vec![Value::Null, s("r2c2"), s("r2c3")]);
        assert_eq!(grid[3], vec![s("line1\nline2"), Value::Null, Value::Null]);
    }

    #[test]
    fn paragraphs_follow_the_cursor_rules() {
        // Each paragraph is one row, and `<br>` outside a table starts a new row. Text after the last
        // element is never flushed (PhpSpreadsheet has no final flush), so "bold plain" is not a value.
        let grid = read_html_grid("<html><body><p>one</p><p>two<br>after</p><div><b>bold</b> plain</div></body></html>");
        assert_eq!(grid, vec![vec![s("one")], vec![s("two")], vec![s("after")]]);
    }

    #[test]
    fn boolean_data_type_becomes_bool_and_other_types_stay_text() {
        let grid = read_html_grid(r#"<table><tr><td data-type="b">TRUE</td><td data-type="b">0</td><td data-type="s">007</td></tr></table>"#);
        assert_eq!(grid[0], vec![Value::Bool(true), Value::Bool(false), s("007")]);
    }

    #[test]
    fn comment_class_and_head_content_are_not_values() {
        let grid = read_html_grid("<html><head><title>T</title><style>td{color:red}</style></head><body><span class=\"comment\">note</span><h2>H</h2></body></html>");
        assert_eq!(grid, vec![vec![s("H")]]);
    }

    #[test]
    fn a_span_past_the_excel_grid_is_clamped_not_allocated() {
        // One huge colspan used to allocate a dense grid with ~1e11 columns and abort the process.
        let grid = read_html_grid(r#"<table><tr><td colspan="99999999999">a</td><td>b</td></tr></table>"#);
        assert_eq!(grid.len(), 1);
        assert!(grid[0].len() <= crate::column_ref::MAX_COLUMN);
        assert_eq!(grid[0][0], Value::Str("a".into()));
    }

}
