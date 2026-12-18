use crate::value::Value;

/// Column kinds, mirroring `Columns/*` in the PHP package.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum ColumnKind {
    /// `Text`: export `(string)`, import `(string)`, always reads the formatted value.
    Text,
    /// `Number`: export int when the format is integer, else float.
    Number,
    /// `Decimal`: always float.
    Decimal,
    /// `Percentage`: stored as fraction; `whole_numbers` divides/multiplies by 100.
    Percentage { whole_numbers: bool },
    /// `Boolean`: `filter_var(FILTER_VALIDATE_BOOLEAN)` semantics.
    Boolean,
    /// `Date` (`time: false`) and `DateTime`/`Time` (`time: true`). Values are Excel serials
    /// (`Value::Float`); on import the time of day is dropped unless `time` is set.
    Date { time: bool },
    /// `Enum`: a PHP backed or unit enum. Rust has no enum objects, so the cases are listed on
    /// the column (`Column::enum_cases`). `backed` = the enum has values (`BackedEnum`);
    /// `by_name` = `byName()` was called.
    Enum { backed: bool, by_name: bool },
    /// `EmptyCell`: always writes and reads `null`.
    Empty,
    /// `Hyperlink`: writes the value as text with a link; reads the value, or the link's URL or
    /// tooltip when `read` asks for it (PHP `url()` / `tooltip()` without arguments).
    Hyperlink { read: LinkRead },
    /// `RichText`: the value is HTML, written as rich text runs (`rich_text::html_to_runs`). The cell's
    /// plain text is written as the value. On import the value is the plain text (rich runs are not read).
    RichText,
}

/// What a `Hyperlink` column reads on import.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum LinkRead {
    Value,
    Url,
    Tooltip,
}

/// A typed column definition: heading title, source key and kind.
#[derive(Debug, Clone)]
pub struct Column {
    pub title: String,
    /// Output key: the key the value is read back under (`Column::key()` in PHP).
    pub key: String,
    /// Heading matched on import (`Column::headingKey()` in PHP). Renaming `key`
    /// must not change which heading is matched.
    pub heading_key: String,
    pub kind: ColumnKind,
    /// Tri-state in PHP; here `false` means "use the sheet default".
    pub nullable: bool,
    /// `Enum` cases as `(name, backed value)`. Empty means no `of()` class: values pass through.
    pub enum_cases: Vec<(String, Value)>,
    /// `Hyperlink::url($url)`: a fixed URL for every row. `None` means the cell's own value is the URL.
    pub link_url: Option<String>,
    /// `Hyperlink::tooltip($tip)`: a fixed tooltip. `None` falls back to the URL.
    pub link_tooltip: Option<String>,
    /// `Commentable::comment()`: the note written on every data cell of the column (static text).
    pub comment: Option<String>,
    /// The note's author; PhpSpreadsheet uses `Author` when none is given.
    pub comment_author: Option<String>,
}

impl Column {
    /// `Column::make($title)`: the default key is `Str::snake($title)`.
    pub fn make(title: &str, kind: ColumnKind) -> Self {
        let key = crate::heading::snake_key(title);
        Column {
            title: title.to_string(),
            heading_key: key.clone(),
            key,
            kind,
            nullable: false,
            enum_cases: Vec::new(),
            link_url: None,
            link_tooltip: None,
            comment: None,
            comment_author: None,
        }
    }

    /// `Hyperlink::url($url)` with a fixed URL.
    pub fn with_link_url(mut self, url: &str) -> Self {
        self.link_url = Some(url.to_string());
        self
    }

    /// `comment($text, $author)`. Empty text writes no comment, as PHP does.
    pub fn with_comment(mut self, text: &str, author: Option<&str>) -> Self {
        self.comment = Some(text.to_string());
        self.comment_author = author.map(str::to_string);
        self
    }

    /// `Hyperlink::tooltip($tip)` with a fixed tooltip.
    pub fn with_link_tooltip(mut self, tooltip: &str) -> Self {
        self.link_tooltip = Some(tooltip.to_string());
        self
    }

    /// The rich text runs a `RichText` column writes for one value (`None` for other kinds).
    pub fn rich_runs(&self, value: &Value) -> Option<Vec<crate::rich_text::RichRun>> {
        matches!(self.kind, ColumnKind::RichText).then(|| crate::rich_text::html_to_runs(&value.to_text()))
    }

    /// `(url, tooltip)` of the link a `Hyperlink` column writes for one value, as PHP's `writing()` callback:
    /// the URL is the fixed URL or the value; the tooltip is the fixed tooltip, else the fixed URL, else the value.
    /// No link is written when the URL is empty (PhpSpreadsheet writes no `<hyperlink>` element then).
    pub fn hyperlink_for(&self, value: &Value) -> Option<(String, String)> {
        if !matches!(self.kind, ColumnKind::Hyperlink { .. }) {
            return None;
        }
        let text = value.to_text();
        let url = self.link_url.clone().unwrap_or_else(|| text.clone());
        if url.is_empty() {
            return None;
        }
        let tooltip = self.link_tooltip.clone().or_else(|| self.link_url.clone()).unwrap_or(text);
        Some((url, tooltip))
    }

    /// `Enum::of($class)`: the cases to match against. The backed value is `Value` and the name is text.
    pub fn with_enum_cases(mut self, cases: Vec<(String, Value)>) -> Self {
        self.enum_cases = cases;
        self
    }

    /// Renames the output key only; matching on import still uses `heading_key`.
    pub fn with_key(mut self, key: &str) -> Self {
        self.key = key.to_string();
        self
    }

    pub fn nullable(mut self) -> Self {
        self.nullable = true;
        self
    }

    /// Export: convert a value to the cell value written to the file.
    pub fn to_excel(&self, value: &Value) -> Value {
        if self.nullable && matches!(value, Value::Null) {
            return Value::Null;
        }
        match self.kind {
            ColumnKind::Empty => Value::Null,
            ColumnKind::Enum { backed, by_name } => {
                // Input is the case name (Rust's stand-in for the enum object). Unknown input
                // passes through, as PHP returns non-enum values unchanged.
                match self.enum_cases.iter().find(|(name, _)| *name == value.to_text()) {
                    Some((_, backed_value)) if backed && !by_name => backed_value.clone(),
                    Some((name, _)) => Value::Str(name.clone()),
                    None => value.clone(),
                }
            }
            ColumnKind::Text | ColumnKind::Hyperlink { .. } => Value::Str(value.to_text()),
            ColumnKind::RichText => Value::Str(crate::rich_text::plain_text(&crate::rich_text::html_to_runs(&value.to_text()))),
            // Not nullable: `(int) null` is written as 0, as in Writeable::resolveValue.
            ColumnKind::Number => Value::Int(php_cast_int(value)),
            ColumnKind::Decimal => Value::Float(as_f64(value)),
            ColumnKind::Percentage { whole_numbers } => {
                let f = as_f64(value);
                Value::Float(if whole_numbers { f / 100.0 } else { f })
            }
            ColumnKind::Boolean => Value::Bool(parse_bool(value)),
            // Date::toExcelValue: numbers are already serials and are kept as they are (no time
            // truncation); a string is parsed as a date; anything else is (float) of a non-date string, i.e. 0.
            ColumnKind::Date { .. } => match value {
                Value::Int(i) => Value::Int(*i),
                Value::Float(f) => Value::Float(*f),
                other => Value::Float(
                    crate::dates::php_date_string_to_excel(&other.to_text()).unwrap_or(0.0),
                ),
            },
        }
    }

    /// Import: convert a read cell value to the value handed to the user.
    /// A blank value with `nullable` becomes `Null` (PHP `blank()` semantics).
    pub fn from_cell(&self, value: &Value) -> Value {
        if self.nullable && is_blank(value) {
            return Value::Null;
        }
        match self.kind {
            ColumnKind::Empty => Value::Null,
            ColumnKind::Enum { backed, by_name } => {
                if self.enum_cases.is_empty() {
                    return value.clone();
                }
                // tryFrom() for backed enums (matches the backed value), otherwise the name.
                // A miss is null, as PHP's tryFrom()/loop returns null.
                let hit = if backed && !by_name {
                    self.enum_cases
                        .iter()
                        .find(|(_, v)| v.to_text() == value.to_text())
                } else {
                    self.enum_cases.iter().find(|(name, _)| *name == value.to_text())
                };
                match hit {
                    Some((name, _)) => Value::Str(name.clone()),
                    None => Value::Null,
                }
            }
            // PHP `Hyperlink::value()` returns the cell's null for an empty cell (URL and tooltip read '').
            ColumnKind::Hyperlink { .. } if matches!(value, Value::Null) => Value::Null,
            ColumnKind::RichText => Value::Str(value.to_text()),
            ColumnKind::Text | ColumnKind::Hyperlink { .. } => Value::Str(value.to_text()),
            ColumnKind::Number => Value::Int(php_cast_int(value)),
            ColumnKind::Decimal => Value::Float(as_f64(value)),
            ColumnKind::Percentage { whole_numbers } => {
                let f = as_f64(value);
                Value::Float(if whole_numbers { f * 100.0 } else { f })
            }
            ColumnKind::Boolean => Value::Bool(parse_bool(value)),
            ColumnKind::Date { time } => {
                let serial = as_f64(value);
                Value::Float(if time { serial } else { serial.floor() })
            }
        }
    }
}

/// `Number` cast: `(int) $value` in PHP.
fn php_cast_int(value: &Value) -> i64 {
    match value {
        Value::Int(i) => *i,
        other => crate::dates::php_int(as_f64(other)),
    }
}

/// Laravel `blank()`: null, empty/whitespace-only string.
fn is_blank(value: &Value) -> bool {
    match value {
        Value::Null => true,
        Value::Str(s) => s.trim().is_empty(),
        _ => false,
    }
}

fn as_f64(value: &Value) -> f64 {
    match value {
        Value::Null => 0.0,
        Value::Bool(b) => {
            if *b {
                1.0
            } else {
                0.0
            }
        }
        Value::Int(i) => *i as f64,
        Value::Float(f) => *f,
        // PHP `(float) "abc"` is 0.0; `(float) "12abc"` is 12.0. Mirror the prefix rule.
        Value::Str(s) => parse_numeric_prefix(s),
    }
}

fn parse_numeric_prefix(s: &str) -> f64 {
    let t = s.trim_start();
    let mut end = 0;
    let bytes = t.as_bytes();
    if end < bytes.len() && (bytes[end] == b'+' || bytes[end] == b'-') {
        end += 1;
    }
    let mut seen_digit = false;
    let mut seen_dot = false;
    while end < bytes.len() {
        let c = bytes[end];
        if c.is_ascii_digit() {
            seen_digit = true;
        } else if c == b'.' && !seen_dot {
            seen_dot = true;
        } else {
            break;
        }
        end += 1;
    }
    if !seen_digit {
        return 0.0;
    }
    // Optional exponent: only taken when followed by digits (optionally signed).
    if end < bytes.len() && (bytes[end] == b'e' || bytes[end] == b'E') {
        let mut e = end + 1;
        if e < bytes.len() && (bytes[e] == b'+' || bytes[e] == b'-') {
            e += 1;
        }
        let exp_start = e;
        while e < bytes.len() && bytes[e].is_ascii_digit() {
            e += 1;
        }
        if e > exp_start {
            end = e;
        }
    }
    t[..end].parse::<f64>().unwrap_or(0.0)
}

/// `filter_var($v, FILTER_VALIDATE_BOOLEAN)`: "1","true","on","yes" -> true, else false.
fn parse_bool(value: &Value) -> bool {
    match value {
        Value::Bool(b) => *b,
        Value::Null => false,
        // filter_var converts to string first, so 2 and 1.5 are not "1" and are false.
        other => matches!(
            other.to_text().trim().to_ascii_lowercase().as_str(),
            "1" | "true" | "on" | "yes"
        ),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn date_export_follows_php_date_to_excel_value() {
        let c = Column::make("When", ColumnKind::Date { time: false });
        // Numbers are serials and keep their time of day (PHP returns them unchanged).
        assert_eq!(c.to_excel(&Value::Float(45292.75)), Value::Float(45292.75));
        assert_eq!(c.to_excel(&Value::Int(45292)), Value::Int(45292));
        // Date strings become serials (PhpSpreadsheet stringToExcel values).
        assert_eq!(c.to_excel(&Value::Str("2024-01-15".into())), Value::Float(45306.0));
        assert_eq!(c.to_excel(&Value::Str("2024-01-15 10:30:00".into())), Value::Float(45306.4375));
        assert_eq!(c.to_excel(&Value::Str("15/01/2024".into())), Value::Float(45306.0));
        // Not a date: (float) false = 0; an impossible date too.
        assert_eq!(c.to_excel(&Value::Str("abc".into())), Value::Float(0.0));
        assert_eq!(c.to_excel(&Value::Str("2024-02-30".into())), Value::Float(0.0));
        assert_eq!(c.to_excel(&Value::Str("2024".into())), Value::Float(0.0));
    }

    #[test]
    fn number_cast_is_php_int_with_modular_overflow() {
        let c = Column::make("N", ColumnKind::Number);
        // Values from PHP 8.3: (int)1e30, (int)-1e30, (int)NAN, (int)INF, (int)2.9.
        assert_eq!(c.to_excel(&Value::Float(1e30)), Value::Int(5076964154930102272));
        assert_eq!(c.to_excel(&Value::Float(-1e30)), Value::Int(-5076964154930102272));
        assert_eq!(c.to_excel(&Value::Float(f64::NAN)), Value::Int(0));
        assert_eq!(c.to_excel(&Value::Float(f64::INFINITY)), Value::Int(0));
        assert_eq!(c.to_excel(&Value::Float(2.9)), Value::Int(2));
        assert_eq!(c.to_excel(&Value::Int(i64::MAX)), Value::Int(i64::MAX));
    }


    #[test]
    fn number_export_is_int() {
        let c = Column::make("Qty", ColumnKind::Number);
        assert_eq!(c.to_excel(&Value::Str("12abc".into())), Value::Int(12));
    }

    #[test]
    fn percentage_whole_numbers_round_trip() {
        let c = Column::make("Rate", ColumnKind::Percentage { whole_numbers: true });
        assert_eq!(c.to_excel(&Value::Int(10)), Value::Float(0.1));
        assert_eq!(c.from_cell(&Value::Float(0.1)), Value::Float(10.0));
    }

    #[test]
    fn boolean_strings() {
        let c = Column::make("Ok", ColumnKind::Boolean);
        assert_eq!(c.from_cell(&Value::Str("yes".into())), Value::Bool(true));
        assert_eq!(c.from_cell(&Value::Str("0".into())), Value::Bool(false));
    }

    #[test]
    fn enum_backed_and_named_cases() {
        let cases = vec![("Active".to_string(), Value::Int(1)), ("Gone".to_string(), Value::Int(0))];
        let backed = Column::make("Status", ColumnKind::Enum { backed: true, by_name: false })
            .with_enum_cases(cases.clone());
        assert_eq!(backed.to_excel(&Value::Str("Active".into())), Value::Int(1));
        assert_eq!(backed.from_cell(&Value::Float(0.0)), Value::Str("Gone".into()));
        assert_eq!(backed.from_cell(&Value::Int(9)), Value::Null);

        let named = Column::make("Status", ColumnKind::Enum { backed: true, by_name: true })
            .with_enum_cases(cases.clone());
        assert_eq!(named.to_excel(&Value::Str("Active".into())), Value::Str("Active".into()));
        assert_eq!(named.from_cell(&Value::Str("Gone".into())), Value::Str("Gone".into()));

        // Without a class (no cases) values pass through unchanged.
        let plain = Column::make("Status", ColumnKind::Enum { backed: false, by_name: false });
        assert_eq!(plain.to_excel(&Value::Int(5)), Value::Int(5));
    }

    #[test]
    fn hyperlink_rules_match_phpspreadsheet_writing() {
        // Expected values from the PHP reference (e2e HyperlinkTest, dump_links.php).
        let plain = Column::make("Site", ColumnKind::Hyperlink { read: LinkRead::Value });
        let v = |s: &str| Value::Str(s.into());
        assert_eq!(plain.hyperlink_for(&v("https://x.test/a")), Some(("https://x.test/a".into(), "https://x.test/a".into())));
        assert_eq!(plain.hyperlink_for(&v("")), None, "an empty URL writes no link");
        assert_eq!(plain.hyperlink_for(&Value::Int(123)), Some(("123".into(), "123".into())));
        let fixed = Column::make("Link", ColumnKind::Hyperlink { read: LinkRead::Value }).with_link_url("https://example.com/static");
        assert_eq!(fixed.hyperlink_for(&v("Alpha")), Some(("https://example.com/static".into(), "https://example.com/static".into())));
        assert_eq!(fixed.hyperlink_for(&v("")), Some(("https://example.com/static".into(), "https://example.com/static".into())));
        let tip = Column::make("Tip", ColumnKind::Hyperlink { read: LinkRead::Value }).with_link_tooltip("Open it");
        assert_eq!(tip.hyperlink_for(&v("Beta")), Some(("Beta".into(), "Open it".into())));
        assert_eq!(tip.hyperlink_for(&v("")), None);
        let both = Column::make("Both", ColumnKind::Hyperlink { read: LinkRead::Value }).with_link_url("https://a.test").with_link_tooltip("T");
        assert_eq!(both.hyperlink_for(&v("Gamma")), Some(("https://a.test".into(), "T".into())));
        // Not a hyperlink column: no link.
        assert_eq!(Column::make("Text", ColumnKind::Text).hyperlink_for(&v("x")), None);
    }

    #[test]
    fn empty_cell_is_always_null() {
        let c = Column::make("Blank", ColumnKind::Empty);
        assert_eq!(c.to_excel(&Value::Str("x".into())), Value::Null);
        assert_eq!(c.from_cell(&Value::Int(3)), Value::Null);
    }

    #[test]
    fn nullable_blank_becomes_null() {
        let c = Column::make("Note", ColumnKind::Text).nullable();
        assert_eq!(c.from_cell(&Value::Str("   ".into())), Value::Null);
    }
}
