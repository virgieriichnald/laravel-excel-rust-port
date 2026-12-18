/// A cell value. Mirrors the PHP distinction between `null`, `''`, `0` and `false`:
/// only `Null` and empty `Str` count as "empty" (see `is_empty`).
#[derive(Debug, Clone, PartialEq)]
pub enum Value {
    Null,
    Bool(bool),
    Int(i64),
    Float(f64),
    Str(String),
}

/// A number read from a file: a whole number is an `Int`, anything else a `Float`. This is how
/// Laravel's import types numbers (`1` is `int`, `2.5` is `float`), for XLSX and ODS alike.
pub fn number_value(n: f64) -> Value {
    if n.fract() == 0.0 && n.abs() < 9_007_199_254_740_992.0 {
        Value::Int(n as i64)
    } else {
        Value::Float(n)
    }
}

impl Value {
    /// Matches `Row::isEmpty` in PHP: only `null` and `''` are empty.
    pub fn is_empty(&self) -> bool {
        match self {
            Value::Null => true,
            Value::Str(s) => s.is_empty(),
            _ => false,
        }
    }

    /// Text form used when a value is written to CSV or compared as a string.
    pub fn to_text(&self) -> String {
        match self {
            Value::Null => String::new(),
            Value::Bool(true) => "1".to_string(),
            Value::Bool(false) => String::new(),
            Value::Int(i) => i.to_string(),
            Value::Float(f) => float_to_text(*f),
            Value::Str(s) => s.clone(),
        }
    }
}

/// PHP `(string) $float` with precision 14: integral values below 1e15 print as integers,
/// very large or very small magnitudes use `1.0E+20` style, others use the shortest form.
/// Known deviation: Rust's shortest form can differ from PHP's 14-digit rounding for
/// values with more than 14 significant digits.
fn float_to_text(f: f64) -> String {
    if !f.is_finite() {
        return if f.is_nan() {
            "NAN".to_string()
        } else if f > 0.0 {
            "INF".to_string()
        } else {
            "-INF".to_string()
        };
    }
    if f == 0.0 {
        return "0".to_string();
    }
    let abs = f.abs();
    if f.fract() == 0.0 && abs < 1e15 {
        return format!("{}", f as i64);
    }
    if abs >= 1e15 || abs < 1e-4 {
        // Rust `{:e}` gives e.g. "1e20" or "1.5e-5"; PHP wants "1.0E+20" / "1.5E-5".
        let sci = format!("{:e}", f);
        let (mantissa, exp) = sci.split_once('e').unwrap_or((sci.as_str(), "0"));
        let mantissa = if mantissa.contains('.') {
            mantissa.to_string()
        } else {
            format!("{}.0", mantissa)
        };
        let sign = if exp.starts_with('-') { "" } else { "+" };
        return format!("{}E{}{}", mantissa, sign, exp);
    }
    format!("{}", f)
}

#[cfg(test)]
mod float_tests {
    use super::*;

    #[test]
    fn float_text_matches_php_style() {
        assert_eq!(Value::Float(1e20).to_text(), "1.0E+20");
        assert_eq!(Value::Float(2.0).to_text(), "2");
        assert_eq!(Value::Float(1.5).to_text(), "1.5");
        assert_eq!(Value::Float(0.00001).to_text(), "1.0E-5");
    }
}
