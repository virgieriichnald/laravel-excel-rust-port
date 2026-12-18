//! Run colours as PhpSpreadsheet's `Reader\Xlsx\Styles::readColor` resolves them: an explicit RGB, an
//! indexed colour (workbook palette or the default one), or a theme colour with an optional tint.
//! Output is six hex digits, the value PHP's `getRGB()` gives.

use quick_xml::events::{BytesStart, Event};
use quick_xml::Reader;

/// PhpSpreadsheet `Style\Color::INDEXED_COLORS` (keys 1..): `RRGGBB` by index, generated from the source.
const INDEXED_COLORS: &[&str] = &[
    "000000", // 1
    "FFFFFF", // 2
    "FF0000", // 3
    "00FF00", // 4
    "0000FF", // 5
    "FFFF00", // 6
    "FF00FF", // 7
    "00FFFF", // 8
    "800000", // 9
    "008000", // 10
    "000080", // 11
    "808000", // 12
    "800080", // 13
    "008080", // 14
    "C0C0C0", // 15
    "808080", // 16
    "9999FF", // 17
    "993366", // 18
    "FFFFCC", // 19
    "CCFFFF", // 20
    "660066", // 21
    "FF8080", // 22
    "0066CC", // 23
    "CCCCFF", // 24
    "000080", // 25
    "FF00FF", // 26
    "FFFF00", // 27
    "00FFFF", // 28
    "800080", // 29
    "800000", // 30
    "008080", // 31
    "0000FF", // 32
    "00CCFF", // 33
    "CCFFFF", // 34
    "CCFFCC", // 35
    "FFFF99", // 36
    "99CCFF", // 37
    "FF99CC", // 38
    "CC99FF", // 39
    "FFCC99", // 40
    "3366FF", // 41
    "33CCCC", // 42
    "99CC00", // 43
    "FFCC00", // 44
    "FF9900", // 45
    "FF6600", // 46
    "666699", // 47
    "969696", // 48
    "003366", // 49
    "339966", // 50
    "003300", // 51
    "333300", // 52
    "993300", // 53
    "993366", // 54
    "333399", // 55
    "333333", // 56
];

/// The workbook's colour tables: the theme colours (index 0..11) and the custom indexed palette.
#[derive(Debug, Clone, Default)]
pub struct Colours {
    /// Theme colours in PhpSpreadsheet's order: lt1, dk1, lt2, dk2, then the remaining scheme entries.
    pub theme: Vec<String>,
    /// `styles.xml` `indexedColors`, as stored (ARGB or RGB). Empty when the workbook has none.
    pub palette: Vec<String>,
}

impl Colours {
    /// Reads the theme's `clrScheme` and the styles' indexed palette from their XML parts.
    pub fn from_parts(theme_xml: Option<&str>, styles_xml: Option<&str>) -> Colours {
        Colours {
            theme: theme_xml.map(theme_colours).unwrap_or_default(),
            palette: styles_xml.map(indexed_palette).unwrap_or_default(),
        }
    }

    /// `readColor` for a run's `<color>` element. Missing or unresolvable colours are black.
    pub fn resolve(&self, rgb: Option<&str>, indexed: Option<&str>, theme: Option<&str>, tint: Option<&str>) -> String {
        if let Some(rgb) = rgb {
            return last_six(rgb);
        }
        if let Some(index) = indexed.and_then(|v| v.trim().parse::<i64>().ok()) {
            // PhpSpreadsheet: an index past the workbook palette is looked up at index - 7.
            let found = if index >= 0 && (index as usize) < self.palette.len() {
                Some(last_six(&self.palette[index as usize]))
            } else {
                default_indexed(index.saturating_sub(7)).map(str::to_string)
            };
            return found.unwrap_or_else(|| "000000".into());
        }
        if let Some(index) = theme.and_then(|v| v.trim().parse::<usize>().ok()) {
            let Some(colour) = self.theme.get(index) else {
                return "000000".into();
            };
            return match tint.and_then(|t| t.trim().parse::<f64>().ok()) {
                Some(t) => rgb_tint(colour, t),
                None => colour.clone(),
            };
        }
        "000000".into()
    }
}

/// The last six hex digits of an `AARRGGBB` (or `RRGGBB`) value.
fn last_six(argb: &str) -> String {
    if argb.len() >= 6 && argb.is_char_boundary(argb.len() - 6) {
        argb[argb.len() - 6..].to_string()
    } else {
        argb.to_string()
    }
}

/// `INDEXED_COLORS[key]` for keys 1..=56; other keys have no colour.
fn default_indexed(key: i64) -> Option<&'static str> {
    if (1..=INDEXED_COLORS.len() as i64).contains(&key) {
        Some(INDEXED_COLORS[(key - 1) as usize])
    } else {
        None
    }
}

fn attr(e: &BytesStart, name: &str) -> Option<String> {
    e.attributes()
        .flatten()
        .find(|a| a.key.as_ref() == name)
        .map(|a| a.value.to_string())
}

/// Theme colours in PhpSpreadsheet's order: `lt1`, `dk1`, `lt2`, `dk2` first, the other scheme entries in
/// document order after them. A system colour uses its `lastClr`.
fn theme_colours(xml: &str) -> Vec<String> {
    let mut entries: Vec<(String, String)> = Vec::new();
    let mut reader = Reader::from_str(xml);
    let mut in_scheme = false;
    let mut current: Option<String> = None;
    while let Ok(event) = reader.read_event() {
        match event {
            Event::Start(e) if e.local_name().as_ref() == "clrScheme" => in_scheme = true,
            Event::End(e) if e.local_name().as_ref() == "clrScheme" => break,
            Event::Start(e) | Event::Empty(e) if in_scheme => {
                let name = e.local_name().as_ref().to_string();
                match name.as_str() {
                    "sysClr" => {
                        if let (Some(key), Some(v)) = (current.take(), attr(&e, "lastClr")) {
                            entries.push((key, v));
                        }
                    }
                    "srgbClr" => {
                        if let (Some(key), Some(v)) = (current.take(), attr(&e, "val")) {
                            entries.push((key, v));
                        }
                    }
                    // A scheme entry (dk1, lt1, accent1, ...) names the colour its child gives.
                    _ => current = Some(name),
                }
            }
            Event::End(e) if in_scheme && e.local_name().as_ref() != "clrScheme" => {}
            Event::Eof => break,
            _ => {}
        }
    }
    let order = ["lt1", "dk1", "lt2", "dk2"];
    let mut slots: Vec<Option<String>> = vec![None; order.len()];
    let mut extra = Vec::new();
    for (key, value) in entries {
        match order.iter().position(|k| *k == key) {
            Some(pos) => slots[pos] = Some(value),
            None => extra.push(value),
        }
    }
    slots.into_iter().map(|s| s.unwrap_or_else(|| "000000".into())).chain(extra).collect()
}

/// `styles.xml` `colors/indexedColors/rgbColor@rgb`, in order.
fn indexed_palette(xml: &str) -> Vec<String> {
    let mut out = Vec::new();
    let mut reader = Reader::from_str(xml);
    while let Ok(event) = reader.read_event() {
        match event {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "rgbColor" => {
                if let Some(rgb) = attr(&e, "rgb") {
                    out.push(rgb);
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    out
}

/// PhpSpreadsheet `Style\RgbTint::rgbAndTintToRgb`: tint applied in HLS, six uppercase hex digits.
pub fn rgb_tint(hex: &str, tint: f64) -> String {
    let tint = tint.clamp(-1.0, 1.0);
    let channel = |range: std::ops::Range<usize>| u32::from_str_radix(hex.get(range).unwrap_or("00"), 16).unwrap_or(0) as f64;
    let (r, g, b) = (channel(0..2), channel(2..4), channel(4..6));

    let (hue, lum, sat) = rgb_to_ms_hls(r, g, b);
    let new_lum = tint_luminance(tint, lum);
    let (r, g, b) = hls_to_rgb(hue as f64 / HLSMAX, new_lum as f64 / HLSMAX, sat as f64 / HLSMAX);
    format!(
        "{:02X}{:02X}{:02X}",
        (r * RGBMAX).round() as u32,
        (g * RGBMAX).round() as u32,
        (b * RGBMAX).round() as u32
    )
}

const RGBMAX: f64 = 255.0;
const HLSMAX: f64 = 240.0;

fn rgb_to_ms_hls(r: f64, g: f64, b: f64) -> (i64, i64, i64) {
    let (r, g, b) = (r / RGBMAX, g / RGBMAX, b / RGBMAX);
    let (hue, lum, sat) = rgb_to_hls(r, g, b);
    (
        (hue * HLSMAX).round() as i64,
        (lum * HLSMAX).round() as i64,
        (sat * HLSMAX).round() as i64,
    )
}

fn rgb_to_hls(red: f64, green: f64, blue: f64) -> (f64, f64, f64) {
    let maxc = red.max(green).max(blue);
    let minc = red.min(green).min(blue);
    let luminance = (minc + maxc) / 2.0;
    if minc == maxc {
        return (0.0, luminance, 0.0);
    }
    let max_minus_min = maxc - minc;
    let sat = if luminance <= 0.5 {
        max_minus_min / (maxc + minc)
    } else {
        max_minus_min / (2.0 - maxc - minc)
    };
    let rc = (maxc - red) / max_minus_min;
    let gc = (maxc - green) / max_minus_min;
    let bc = (maxc - blue) / max_minus_min;
    let h = if red == maxc {
        bc - gc
    } else if green == maxc {
        2.0 + rc - bc
    } else {
        4.0 + gc - rc
    };
    (positive_decimal_part(h / 6.0), luminance, sat)
}

fn tint_luminance(tint: f64, luminance: i64) -> i64 {
    let l = luminance as f64;
    if tint < 0.0 {
        (l * (1.0 + tint)).round() as i64
    } else {
        (l * (1.0 - tint) + (HLSMAX - HLSMAX * (1.0 - tint))).round() as i64
    }
}

fn hls_to_rgb(hue: f64, lum: f64, sat: f64) -> (f64, f64, f64) {
    if sat == 0.0 {
        return (lum, lum, lum);
    }
    let m2 = if lum <= 0.5 { lum * (1.0 + sat) } else { lum + sat - lum * sat };
    let m1 = 2.0 * lum - m2;
    let third = 1.0 / 3.0;
    (
        v_function(m1, m2, hue + third),
        v_function(m1, m2, hue),
        v_function(m1, m2, hue - third),
    )
}

fn v_function(m1: f64, m2: f64, hue: f64) -> f64 {
    let hue = positive_decimal_part(hue);
    if hue < 1.0 / 6.0 {
        m1 + (m2 - m1) * hue * 6.0
    } else if hue < 0.5 {
        m2
    } else if hue < 2.0 / 3.0 {
        m1 + (m2 - m1) * (2.0 / 3.0 - hue) * 6.0
    } else {
        m1
    }
}

/// PHP `fmod($x, 1.0)` made non-negative.
fn positive_decimal_part(x: f64) -> f64 {
    let v = x % 1.0;
    if v >= 0.0 {
        v
    } else {
        1.0 + v
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn indexed_colours_follow_phpspreadsheet_lookup() {
        let c = Colours::default();
        // With no workbook palette, index 10 is default key 3 (red), as PhpSpreadsheet gives.
        assert_eq!(c.resolve(None, Some("10"), None, None), "FF0000");
        // Index 2 is key -5: no colour, so black.
        assert_eq!(c.resolve(None, Some("2"), None, None), "000000");
        assert_eq!(c.resolve(None, Some("64"), None, None), "000000");
    }

    #[test]
    fn workbook_colours_match_phpspreadsheet_reader() {
        // Values from PhpSpreadsheet 5.13 (PHP 8.3) reading workbooks with these run colours.
        let theme = ["FFFFFF", "000000", "EEECE1", "1F497D", "4F81BD", "C0504D", "9BBB59", "8064A2", "4BACC6", "F79646", "0000FF", "800080"]
            .into_iter()
            .map(String::from)
            .collect();
        let c = Colours { theme, palette: Vec::new() };
        assert_eq!(c.resolve(None, None, Some("2"), None), "EEECE1");
        assert_eq!(c.resolve(None, None, Some("4"), Some("0.4")), "96B3D8");
        assert_eq!(c.resolve(None, None, Some("5"), Some("-0.25")), "953735");
        assert_eq!(c.resolve(None, None, Some("8"), None), "4BACC6");
        assert_eq!(c.resolve(None, None, Some("10"), None), "0000FF");
        for index in ["2", "3", "8", "64"] {
            assert_eq!(c.resolve(None, Some(index), None, None), "000000", "indexed {index}");
        }
        assert_eq!(c.resolve(None, Some("9"), None, None), "FFFFFF");
        assert_eq!(c.resolve(None, Some("10"), None, None), "FF0000");
        assert_eq!(c.resolve(Some("00FF00"), None, None, None), "00FF00");

        let custom = Colours { theme: Vec::new(), palette: vec!["FF112233".into(), "FF445566".into()] };
        assert_eq!(custom.resolve(None, Some("0"), None, None), "112233");
        assert_eq!(custom.resolve(None, Some("1"), None, None), "445566");
        // Past the workbook palette, PhpSpreadsheet looks up index - 7.
        assert_eq!(custom.resolve(None, Some("2"), None, None), "000000");
        assert_eq!(custom.resolve(None, Some("8"), None, None), "000000");
    }

    #[test]
    fn theme_and_tint_match_phpspreadsheet() {
        let theme = vec!["FFFFFF", "000000", "EEECE1", "1F497D", "4F81BD", "C0504D"].into_iter().map(String::from).collect();
        let c = Colours { theme, palette: Vec::new() };
        assert_eq!(c.resolve(None, None, Some("0"), None), "FFFFFF");
        assert_eq!(c.resolve(None, None, Some("3"), None), "1F497D");
        assert_eq!(c.resolve(None, None, Some("1"), Some("0.5")), "808080");
    }
}
