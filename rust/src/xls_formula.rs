//! BIFF8 formula encoding for the XLS writer: a formula's text becomes the reverse-Polish ptg tokens that a
//! FORMULA record holds (PORTING-RUST.md §47). Ptg codes, the reference layout and the function table follow
//! PhpSpreadsheet's `Writer\Xls\Parser`.
//!
//! Only what the writer can encode is supported: cell and range references on the same sheet, numbers,
//! strings up to 255 characters, TRUE/FALSE, the error literals, arithmetic, comparison and `&`, percent,
//! parentheses, and the functions in the table. Anything else is an `Err`, and the caller writes the
//! formula as text.
//!
//! Operator precedence is Excel's, not PhpSpreadsheet's: unary minus binds tighter than `^`, which binds
//! tighter than `*` and `/`, and `^` is not on the level of `+` and `-` as in PhpSpreadsheet's grammar.

use crate::xls_functions::FUNCTIONS;

/// The XLS column limit: columns A to IV.
const MAX_COLUMNS: u16 = 256;
const PTG_EQ: u8 = 0x0B;
const PTG_NE: u8 = 0x0E;
const PTG_LE: u8 = 0x0A;
const PTG_GE: u8 = 0x0C;
const PTG_LT: u8 = 0x09;
const PTG_GT: u8 = 0x0D;
const PTG_CONCAT: u8 = 0x08;
const PTG_ADD: u8 = 0x03;
const PTG_SUB: u8 = 0x04;
const PTG_MUL: u8 = 0x05;
const PTG_DIV: u8 = 0x06;
const PTG_POWER: u8 = 0x07;
const PTG_UPLUS: u8 = 0x12;
const PTG_UMINUS: u8 = 0x13;
const PTG_PERCENT: u8 = 0x14;
const PTG_PAREN: u8 = 0x15;
const PTG_STR: u8 = 0x17;
const PTG_ERR: u8 = 0x1C;
const PTG_BOOL: u8 = 0x1D;
const PTG_INT: u8 = 0x1E;
const PTG_NUM: u8 = 0x1F;
const PTG_FUNC: u8 = 0x41;
const PTG_FUNCVAR: u8 = 0x42;
const PTG_REF: u8 = 0x24;
const PTG_AREA: u8 = 0x25;

/// Binary operators by precedence level, loosest first: comparisons, `&`, `+ -`, `* /`, `^`.
const LEVELS: [&[(&str, u8)]; 5] = [
    &[("=", PTG_EQ), ("<>", PTG_NE), ("<=", PTG_LE), (">=", PTG_GE), ("<", PTG_LT), (">", PTG_GT)],
    &[("&", PTG_CONCAT)],
    &[("+", PTG_ADD), ("-", PTG_SUB)],
    &[("*", PTG_MUL), ("/", PTG_DIV)],
    &[("^", PTG_POWER)],
];

/// Operator symbols, longest first where one is a prefix of another.
const OPS: [&str; 17] = ["<>", "<=", ">=", "=", "<", ">", "+", "-", "*", "/", "^", "&", "%", "(", ")", ",", ":"];

/// The error literals and their BIFF8 codes, as PhpSpreadsheet's `ErrorCode` maps them.
const ERRORS: [(&str, u8); 7] = [
    ("#NULL!", 0x00),
    ("#DIV/0!", 0x07),
    ("#VALUE!", 0x0F),
    ("#REF!", 0x17),
    ("#NAME?", 0x1D),
    ("#NUM!", 0x24),
    ("#N/A", 0x2A),
];

/// Encodes a formula (without its leading `=`) as its ptg tokens.
pub(crate) fn encode(formula: &str) -> Result<Vec<u8>, String> {
    let toks = lex(formula)?;
    let mut parser = Parser { toks: &toks, pos: 0, out: Vec::new() };
    parser.binary(0)?;
    if parser.pos != toks.len() {
        return Err("unexpected token after the formula".to_string());
    }
    Ok(parser.out)
}

#[derive(Debug, Clone, Copy, PartialEq)]
struct Cell {
    /// Zero-based row and column.
    row: u16,
    col: u16,
    row_relative: bool,
    col_relative: bool,
}

#[derive(Debug, Clone, PartialEq)]
enum Tok {
    /// `plain_integer` is set for a literal of digits only, which PhpSpreadsheet writes as an integer ptg.
    Num { value: f64, plain_integer: bool },
    Str(String),
    Bool(bool),
    Err(u8),
    Cell(Cell),
    /// A word followed by `(`: a function name.
    Name(String),
    Op(&'static str),
}

fn lex(src: &str) -> Result<Vec<Tok>, String> {
    let chars: Vec<char> = src.chars().collect();
    let mut toks = Vec::new();
    let mut i = 0;
    while i < chars.len() {
        let c = chars[i];
        if c.is_whitespace() {
            i += 1;
        } else if c == '"' {
            let mut text = String::new();
            i += 1;
            loop {
                match chars.get(i) {
                    None => return Err("unterminated string in formula".to_string()),
                    Some('"') if chars.get(i + 1) == Some(&'"') => {
                        text.push('"');
                        i += 2;
                    }
                    Some('"') => {
                        i += 1;
                        break;
                    }
                    Some(&ch) => {
                        text.push(ch);
                        i += 1;
                    }
                }
            }
            toks.push(Tok::Str(text));
        } else if c.is_ascii_digit() || (c == '.' && chars.get(i + 1).is_some_and(char::is_ascii_digit)) {
            let start = i;
            let mut plain_integer = true;
            while chars.get(i).is_some_and(char::is_ascii_digit) {
                i += 1;
            }
            if chars.get(i) == Some(&'.') {
                plain_integer = false;
                i += 1;
                while chars.get(i).is_some_and(char::is_ascii_digit) {
                    i += 1;
                }
            }
            if matches!(chars.get(i), Some('e' | 'E')) {
                let mut j = i + 1;
                if matches!(chars.get(j), Some('+' | '-')) {
                    j += 1;
                }
                if chars.get(j).is_some_and(char::is_ascii_digit) {
                    plain_integer = false;
                    i = j;
                    while chars.get(i).is_some_and(char::is_ascii_digit) {
                        i += 1;
                    }
                }
            }
            let text: String = chars[start..i].iter().collect();
            let value: f64 = text.parse().map_err(|_| format!("bad number {text} in formula"))?;
            if !value.is_finite() {
                return Err(format!("number {text} is out of range"));
            }
            toks.push(Tok::Num { value, plain_integer });
        } else if c == '#' {
            let rest: String = chars[i..].iter().collect();
            let Some(&(text, code)) = ERRORS.iter().find(|(text, _)| rest.starts_with(text)) else {
                return Err("unknown error literal in formula".to_string());
            };
            toks.push(Tok::Err(code));
            i += text.chars().count();
        } else if c.is_ascii_alphabetic() || c == '$' || c == '_' {
            let start = i;
            while chars.get(i).is_some_and(|&ch| ch.is_ascii_alphanumeric() || matches!(ch, '$' | '_' | '.')) {
                i += 1;
            }
            let word: String = chars[start..i].iter().collect();
            if chars.get(i) == Some(&'(') {
                toks.push(Tok::Name(word));
            } else if let Some(cell) = parse_cell(&word)? {
                toks.push(Tok::Cell(cell));
            } else {
                match word.to_ascii_uppercase().as_str() {
                    "TRUE" => toks.push(Tok::Bool(true)),
                    "FALSE" => toks.push(Tok::Bool(false)),
                    _ => return Err(format!("unsupported name {word} in formula")),
                }
            }
        } else {
            let Some(op) = OPS.iter().find(|op| starts_with_at(&chars, i, op)) else {
                return Err(format!("unsupported character {c:?} in formula"));
            };
            toks.push(Tok::Op(op));
            i += op.chars().count();
        }
    }
    Ok(toks)
}

fn starts_with_at(chars: &[char], at: usize, text: &str) -> bool {
    text.chars().enumerate().all(|(k, c)| chars.get(at + k) == Some(&c))
}

/// A cell reference such as `A1` or `$AB$12`. `None` for anything that is not one; a reference beyond the
/// XLS limits (256 columns, 65536 rows) is an error.
fn parse_cell(word: &str) -> Result<Option<Cell>, String> {
    let bytes = word.as_bytes();
    let mut i = 0;
    let col_relative = if bytes.first() == Some(&b'$') {
        i = 1;
        false
    } else {
        true
    };
    let letters_start = i;
    while bytes.get(i).is_some_and(u8::is_ascii_alphabetic) {
        i += 1;
    }
    let letters = &word[letters_start..i];
    if letters.is_empty() || letters.len() > 3 {
        return Ok(None);
    }
    let row_relative = if bytes.get(i) == Some(&b'$') {
        i += 1;
        false
    } else {
        true
    };
    let digits_start = i;
    while bytes.get(i).is_some_and(u8::is_ascii_digit) {
        i += 1;
    }
    if digits_start == i || i != bytes.len() {
        return Ok(None);
    }
    let row: u32 = word[digits_start..].parse().map_err(|_| format!("row in {word} is out of range"))?;
    if row == 0 || row > 65_536 {
        return Err(format!("row in {word} is beyond the XLS limit"));
    }
    let col = letters.bytes().fold(0u32, |acc, b| acc * 26 + u32::from(b.to_ascii_uppercase() - b'A' + 1)) - 1;
    if col >= u32::from(MAX_COLUMNS) {
        return Err(format!("column in {word} is beyond the XLS limit"));
    }
    Ok(Some(Cell { row: (row - 1) as u16, col: col as u16, row_relative, col_relative }))
}

struct Parser<'a> {
    toks: &'a [Tok],
    pos: usize,
    out: Vec<u8>,
}

impl Parser<'_> {
    fn is_op(&self, op: &str) -> bool {
        matches!(self.toks.get(self.pos), Some(Tok::Op(o)) if *o == op)
    }

    fn eat_op(&mut self, op: &str) -> bool {
        let found = self.is_op(op);
        if found {
            self.pos += 1;
        }
        found
    }

    fn expect_op(&mut self, op: &str) -> Result<(), String> {
        if self.eat_op(op) {
            Ok(())
        } else {
            Err(format!("'{op}' expected in formula"))
        }
    }

    /// The binary operators of one precedence level, left to right. The operands are written before
    /// the operator, as RPN needs.
    fn binary(&mut self, level: usize) -> Result<(), String> {
        if level == LEVELS.len() {
            return self.unary();
        }
        self.binary(level + 1)?;
        while let Some(&(_, ptg)) = LEVELS[level].iter().find(|(op, _)| self.is_op(op)) {
            self.pos += 1;
            self.binary(level + 1)?;
            self.out.push(ptg);
        }
        Ok(())
    }

    fn unary(&mut self) -> Result<(), String> {
        if self.eat_op("-") {
            self.unary()?;
            self.out.push(PTG_UMINUS);
        } else if self.eat_op("+") {
            self.unary()?;
            self.out.push(PTG_UPLUS);
        } else {
            self.postfix()?;
        }
        Ok(())
    }

    fn postfix(&mut self) -> Result<(), String> {
        self.primary()?;
        while self.eat_op("%") {
            self.out.push(PTG_PERCENT);
        }
        Ok(())
    }

    fn primary(&mut self) -> Result<(), String> {
        let tok = self.toks.get(self.pos).cloned().ok_or("formula ends too early")?;
        self.pos += 1;
        match tok {
            Tok::Op("(") => {
                self.binary(0)?;
                self.expect_op(")")?;
                self.out.push(PTG_PAREN);
            }
            Tok::Num { value, plain_integer } => {
                if plain_integer && value <= 65_535.0 {
                    self.out.push(PTG_INT);
                    self.out.extend_from_slice(&(value as u16).to_le_bytes());
                } else {
                    self.out.push(PTG_NUM);
                    self.out.extend_from_slice(&value.to_le_bytes());
                }
            }
            Tok::Str(text) => {
                let units = text.encode_utf16().count();
                if units > 255 {
                    return Err("string in formula is longer than 255 characters".to_string());
                }
                let (flags, chars) = crate::xls_export::encode(&text);
                self.out.push(PTG_STR);
                self.out.push(units as u8);
                self.out.push(flags);
                self.out.extend_from_slice(&chars);
            }
            Tok::Bool(b) => self.out.extend_from_slice(&[PTG_BOOL, u8::from(b)]),
            Tok::Err(code) => self.out.extend_from_slice(&[PTG_ERR, code]),
            Tok::Cell(first) => {
                if self.eat_op(":") {
                    let Some(Tok::Cell(second)) = self.toks.get(self.pos).cloned() else {
                        return Err("cell reference expected after ':' in formula".to_string());
                    };
                    self.pos += 1;
                    push_area(&mut self.out, first, second);
                } else {
                    push_ref(&mut self.out, first);
                }
            }
            Tok::Name(name) => {
                let upper = name.to_ascii_uppercase();
                let &(_, index, argc) = FUNCTIONS
                    .iter()
                    .find(|(known, _, _)| *known == upper)
                    .ok_or_else(|| format!("function {name} is not supported in XLS formulas"))?;
                self.expect_op("(")?;
                let mut args = 0usize;
                if !self.eat_op(")") {
                    loop {
                        self.binary(0)?;
                        args += 1;
                        if !self.eat_op(",") {
                            break;
                        }
                    }
                    self.expect_op(")")?;
                }
                if argc >= 0 {
                    if args != argc as usize {
                        return Err(format!("{name} takes {argc} arguments, not {args}"));
                    }
                    self.out.push(PTG_FUNC);
                    self.out.extend_from_slice(&index.to_le_bytes());
                } else {
                    let count = u8::try_from(args).map_err(|_| format!("{name} has too many arguments"))?;
                    self.out.extend_from_slice(&[PTG_FUNCVAR, count]);
                    self.out.extend_from_slice(&index.to_le_bytes());
                }
            }
            Tok::Op(op) => return Err(format!("unexpected '{op}' in formula")),
        }
        Ok(())
    }
}

/// The row, and the column with its relative flags in bits 14 and 15, as BIFF8 stores a cell.
fn push_cell(out: &mut Vec<u8>, cell: Cell) {
    out.extend_from_slice(&cell.row.to_le_bytes());
    let col = cell.col | (u16::from(cell.col_relative) << 14) | (u16::from(cell.row_relative) << 15);
    out.extend_from_slice(&col.to_le_bytes());
}

fn push_ref(out: &mut Vec<u8>, cell: Cell) {
    out.push(PTG_REF);
    push_cell(out, cell);
}

fn push_area(out: &mut Vec<u8>, first: Cell, last: Cell) {
    out.push(PTG_AREA);
    out.extend_from_slice(&first.row.to_le_bytes());
    out.extend_from_slice(&last.row.to_le_bytes());
    let col_first = first.col | (u16::from(first.col_relative) << 14) | (u16::from(first.row_relative) << 15);
    let col_last = last.col | (u16::from(last.col_relative) << 14) | (u16::from(last.row_relative) << 15);
    out.extend_from_slice(&col_first.to_le_bytes());
    out.extend_from_slice(&col_last.to_le_bytes());
}

#[cfg(test)]
mod tests {
    use super::encode;

    #[test]
    fn reference_times_integer() {
        // A1 is row 0, column 0, both relative; 2 is an integer ptg.
        assert_eq!(encode("A1*2").unwrap(), vec![0x24, 0, 0, 0, 0xC0, 0x1E, 2, 0, 0x05]);
    }

    #[test]
    fn absolute_reference_has_no_relative_flags() {
        assert_eq!(encode("$B$3").unwrap(), vec![0x24, 2, 0, 1, 0]);
    }

    #[test]
    fn variable_argument_function_over_a_range() {
        // SUM is index 4 with a variable argument count.
        let expected = vec![0x25, 0, 0, 1, 0, 0, 0xC0, 1, 0xC0, 0x42, 1, 4, 0];
        assert_eq!(encode("SUM(A1:B2)").unwrap(), expected);
    }

    #[test]
    fn fixed_argument_function() {
        // ISNA is index 2 with one argument.
        assert_eq!(encode("ISNA(A1)").unwrap(), vec![0x24, 0, 0, 0, 0xC0, 0x41, 2, 0]);
        assert!(encode("ISNA(A1,B1)").is_err());
    }

    #[test]
    fn strings_with_doubled_quotes() {
        assert_eq!(encode("\"a\"\"b\"").unwrap(), vec![0x17, 3, 0, b'a', b'"', b'b']);
        assert_eq!(encode("\"€\"").unwrap(), vec![0x17, 1, 1, 0xAC, 0x20]);
    }

    #[test]
    fn booleans_errors_and_percent() {
        assert_eq!(encode("TRUE").unwrap(), vec![0x1D, 1]);
        assert_eq!(encode("#N/A").unwrap(), vec![0x1C, 0x2A]);
        assert_eq!(encode("#DIV/0!").unwrap(), vec![0x1C, 0x07]);
        assert_eq!(encode("(1+2)%").unwrap(), vec![0x1E, 1, 0, 0x1E, 2, 0, 0x03, 0x15, 0x14]);
    }

    #[test]
    fn unary_minus_and_precedence() {
        assert_eq!(encode("-A1").unwrap(), vec![0x24, 0, 0, 0, 0xC0, 0x13]);
        // -2^2 is 4 in Excel: the negation applies first, then the power.
        assert_eq!(encode("-2^2").unwrap(), vec![0x1E, 2, 0, 0x13, 0x1E, 2, 0, 0x07]);
        // 1+2*3 multiplies first.
        assert_eq!(encode("1+2*3").unwrap(), vec![0x1E, 1, 0, 0x1E, 2, 0, 0x1E, 3, 0, 0x05, 0x03]);
    }

    #[test]
    fn floats_are_num_ptgs() {
        let mut expected = vec![0x1F];
        expected.extend_from_slice(&1.5f64.to_le_bytes());
        assert_eq!(encode("1.5").unwrap(), expected);
    }

    #[test]
    fn unsupported_formulas_are_errors() {
        assert!(encode("Sheet1!A1").is_err());
        assert!(encode("NOSUCH(1)").is_err());
        assert!(encode("A1;B1").is_err());
        assert!(encode("XFE1").is_err());
        assert!(encode("A0").is_err());
        assert!(encode("1+").is_err());
        assert!(encode("(1").is_err());
    }
}
