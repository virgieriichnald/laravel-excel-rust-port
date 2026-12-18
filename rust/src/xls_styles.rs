//! Cell formats of an XLS workbook: the FONT, FORMAT, XF and PALETTE records (PORTING-RUST.md §64).
//! Indices and byte layout follow PhpSpreadsheet's `Writer\Xls` (`Workbook`, `Font`, `Xf`, `Style\CellBorder`,
//! `Style\CellFill`, `Style\CellAlignment`).

use crate::style::{BorderLine, CellStyle, Edge, HAlign};
use crate::xls_export::{encode, short_string};

/// The XF of a cell with no style: the default cell format, after the 15 style XFs.
pub const CELL_XF: u16 = 15;
/// Custom XFs follow the default cell XF.
const FIRST_CUSTOM_XF: u16 = 16;
/// Ids of custom number formats; the ids below are built in.
const FIRST_FORMAT_ID: u16 = 164;
/// Calibri 11pt in twips (1/20 point).
const DEFAULT_TWIPS: u16 = 220;
/// Font colour "automatic".
const AUTO_COLOUR: u16 = 0x7FFF;
/// The default background pattern colour of a cell. The foreground default is palette slot 9 (white, `FFFFFF`):
/// PhpSpreadsheet gives every XF the fill colour `FFFFFF`, which is that slot.
const DEFAULT_FG: u8 = 9;
const DEFAULT_BG: u16 = 0x41;
/// Palette slots that are always in use: white (the default fill) and black (a border without a colour).
const WHITE_SLOT: usize = 1;
const BLACK_SLOT: usize = 0;
/// Custom colours use palette slots 8 to 57 (PhpSpreadsheet's `addColor` stops at 57).
const FIRST_CUSTOM_COLOUR: u8 = 8;
const LAST_CUSTOM_COLOUR: u8 = 57;
/// A number format code longer than this cannot fit in a FORMAT record.
const MAX_FORMAT_CHARS: usize = 4_000;

/// PhpSpreadsheet's default palette, entries 8 to 63 (`Workbook::setPaletteXl97`), as RGB.
const DEFAULT_PALETTE: [[u8; 3]; 56] = [
    [0x00,0x00,0x00],
    [0xFF,0xFF,0xFF],
    [0xFF,0x00,0x00],
    [0x00,0xFF,0x00],
    [0x00,0x00,0xFF],
    [0xFF,0xFF,0x00],
    [0xFF,0x00,0xFF],
    [0x00,0xFF,0xFF],
    [0x80,0x00,0x00],
    [0x00,0x80,0x00],
    [0x00,0x00,0x80],
    [0x80,0x80,0x00],
    [0x80,0x00,0x80],
    [0x00,0x80,0x80],
    [0xC0,0xC0,0xC0],
    [0x80,0x80,0x80],
    [0x99,0x99,0xFF],
    [0x99,0x33,0x66],
    [0xFF,0xFF,0xCC],
    [0xCC,0xFF,0xFF],
    [0x66,0x00,0x66],
    [0xFF,0x80,0x80],
    [0x00,0x66,0xCC],
    [0xCC,0xCC,0xFF],
    [0x00,0x00,0x80],
    [0xFF,0x00,0xFF],
    [0xFF,0xFF,0x00],
    [0x00,0xFF,0xFF],
    [0x80,0x00,0x80],
    [0x80,0x00,0x00],
    [0x00,0x80,0x80],
    [0x00,0x00,0xFF],
    [0x00,0xCC,0xFF],
    [0xCC,0xFF,0xFF],
    [0xCC,0xFF,0xCC],
    [0xFF,0xFF,0x99],
    [0x99,0xCC,0xFF],
    [0xFF,0x99,0xCC],
    [0xCC,0x99,0xFF],
    [0xFF,0xCC,0x99],
    [0x33,0x66,0xFF],
    [0x33,0xCC,0xCC],
    [0x99,0xCC,0x00],
    [0xFF,0xCC,0x00],
    [0xFF,0x99,0x00],
    [0xFF,0x66,0x00],
    [0x66,0x66,0x99],
    [0x96,0x96,0x96],
    [0x00,0x33,0x66],
    [0x33,0x99,0x66],
    [0x00,0x33,0x00],
    [0x33,0x33,0x00],
    [0x99,0x33,0x00],
    [0x99,0x33,0x66],
    [0x33,0x33,0x99],
    [0x33,0x33,0x33],
];

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct FontKey {
    twips: u16,
    bold: bool,
    italic: bool,
    colour: Option<u8>,
}

impl FontKey {
    fn plain() -> FontKey {
        FontKey { twips: DEFAULT_TWIPS, bold: false, italic: false, colour: None }
    }
}

/// One border side: its BIFF line code (0 for none) and palette colour (0 when there is no line).
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
struct Side {
    line: u8,
    colour: u8,
}

/// The attributes of one custom XF.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct XfKey {
    /// Position in the font table.
    font: usize,
    /// FORMAT id, 0 for General.
    format: u16,
    /// Horizontal alignment code (0 general, 1 left, 2 centre, 3 right).
    horizontal: u8,
    wrap: bool,
    /// Palette colour of a solid fill.
    fill: Option<u8>,
    /// Left, right, top, bottom.
    sides: [Side; 4],
}

impl XfKey {
    fn plain() -> XfKey {
        XfKey { font: 0, format: 0, horizontal: 0, wrap: false, fill: None, sides: [Side::default(); 4] }
    }
}

/// The formats of a workbook, built while its cells are written and written out once at the end.
pub struct Styles {
    palette: [[u8; 3]; 56],
    /// Palette slots that a cell refers to. A custom colour may overwrite only a slot that no cell uses, because
    /// the palette is written once, at the end, for every cell.
    referenced: [bool; 56],
    /// Font 0 is the default font.
    fonts: Vec<FontKey>,
    formats: Vec<String>,
    xfs: Vec<XfKey>,
}

impl Default for Styles {
    fn default() -> Self {
        Styles::new()
    }
}

impl Styles {
    pub fn new() -> Styles {
        Styles {
            palette: DEFAULT_PALETTE,
            referenced: {
                let mut used = [false; 56];
                used[WHITE_SLOT] = true;
                used[BLACK_SLOT] = true;
                used
            },
            fonts: vec![FontKey::plain()],
            formats: Vec::new(),
            xfs: Vec::new(),
        }
    }

    /// The XF index of a cell with this style and number format. `format` is the cell's format after the column
    /// format is applied (`None` or `General`: none). Returns `CELL_XF` when nothing differs from the default.
    pub fn xf_for(&mut self, style: &CellStyle, format: Option<&str>) -> Result<u16, String> {
        let format = match format {
            None | Some("General") => 0,
            Some(code) => self.intern_format(code)?,
        };
        let font = FontKey {
            twips: (style.font_size.unwrap_or(11.0) * 20.0).round() as u16,
            bold: style.bold == Some(true),
            italic: style.italic == Some(true),
            colour: match style.font_color {
                Some(rgb) => Some(self.colour(rgb)?),
                None => None,
            },
        };
        let font = self.intern_font(font);
        let fill = match style.fill_color {
            Some(rgb) => Some(self.colour(rgb)?),
            None => None,
        };
        let b = &style.borders;
        let sides = [
            self.side(b.left)?,
            self.side(b.right)?,
            self.side(b.top)?,
            self.side(b.bottom)?,
        ];
        let key = XfKey {
            font,
            format,
            horizontal: match style.horizontal {
                None => 0,
                Some(HAlign::Left) => 1,
                Some(HAlign::Center) => 2,
                Some(HAlign::Right) => 3,
            },
            wrap: style.wrap_text == Some(true),
            fill,
            sides,
        };
        if key == XfKey::plain() {
            return Ok(CELL_XF);
        }
        let position = match self.xfs.iter().position(|x| *x == key) {
            Some(p) => p,
            None => {
                self.xfs.push(key);
                self.xfs.len() - 1
            }
        };
        Ok(FIRST_CUSTOM_XF + position as u16)
    }

    /// A palette colour for `0xRRGGBB`, as PhpSpreadsheet's `addColor`: an entry that already holds the colour
    /// is reused, otherwise the next free custom slot takes it.
    fn colour(&mut self, rgb: u32) -> Result<u8, String> {
        let entry = [(rgb >> 16) as u8, (rgb >> 8) as u8, rgb as u8];
        if let Some(position) = self.palette.iter().position(|e| *e == entry) {
            self.referenced[position] = true;
            return Ok(FIRST_CUSTOM_COLOUR + position as u8);
        }
        // The first slot no cell refers to; defaults that are not in use may be replaced.
        let free = (FIRST_CUSTOM_COLOUR..=LAST_CUSTOM_COLOUR)
            .map(|slot| (slot - FIRST_CUSTOM_COLOUR) as usize)
            .find(|&position| !self.referenced[position])
            .ok_or_else(|| "more colours than the XLS palette holds (56)".to_string())?;
        self.palette[free] = entry;
        self.referenced[free] = true;
        Ok(FIRST_CUSTOM_COLOUR + free as u8)
    }

    fn side(&mut self, edge: Option<Edge>) -> Result<Side, String> {
        let Some(edge) = edge else { return Ok(Side::default()) };
        let line = edge.line.map_or(0, border_code);
        if line == 0 {
            return Ok(Side::default());
        }
        // A border without a colour is black, as PhpSpreadsheet's default border colour.
        let colour = self.colour(edge.color.unwrap_or(0x000000))?;
        Ok(Side { line, colour })
    }

    fn intern_font(&mut self, key: FontKey) -> usize {
        match self.fonts.iter().position(|f| *f == key) {
            Some(p) => p,
            None => {
                self.fonts.push(key);
                self.fonts.len() - 1
            }
        }
    }

    fn intern_format(&mut self, code: &str) -> Result<u16, String> {
        // The record stores UTF-16 units; a format must also fit one record (8224 bytes) with its header.
        let units = code.encode_utf16().count();
        if units > MAX_FORMAT_CHARS || units * 2 + 5 > 8224 {
            return Err(format!("a number format is longer than {MAX_FORMAT_CHARS} characters"));
        }
        let position = match self.formats.iter().position(|f| f == code) {
            Some(p) => p,
            None => {
                self.formats.push(code.to_string());
                self.formats.len() - 1
            }
        };
        Ok(FIRST_FORMAT_ID + position as u16)
    }

    /// The BIFF font index of a font position: index 4 is skipped, as PhpSpreadsheet does (Excel does not read it).
    fn biff_font(position: usize) -> u16 {
        if position < 4 {
            position as u16
        } else {
            position as u16 + 1
        }
    }

    /// The FONT records, data only. Slot 4 holds the default font, and at least five slots are written.
    pub fn font_records(&self) -> Vec<Vec<u8>> {
        let last = Styles::biff_font(self.fonts.len() - 1) as usize;
        let slots = last.max(4) + 1;
        let mut out = Vec::with_capacity(slots);
        for slot in 0..slots {
            let font = match slot {
                4 => FontKey::plain(),
                _ => {
                    let position = if slot < 4 { slot } else { slot - 1 };
                    self.fonts.get(position).copied().unwrap_or(FontKey::plain())
                }
            };
            let mut data = Vec::new();
            data.extend_from_slice(&font.twips.to_le_bytes());
            data.extend_from_slice(&(if font.italic { 0x0002u16 } else { 0 }).to_le_bytes());
            data.extend_from_slice(&font.colour.map_or(AUTO_COLOUR, u16::from).to_le_bytes());
            data.extend_from_slice(&(if font.bold { 700u16 } else { 400 }).to_le_bytes());
            data.extend_from_slice(&0u16.to_le_bytes()); // escapement
            data.extend_from_slice(&[0, 2, 0, 0]); // underline, family (swiss), charset, reserved
            data.extend_from_slice(&short_string("Calibri"));
            out.push(data);
        }
        out
    }

    /// The FORMAT records, data only: the id, then the code as an XLUnicodeString.
    pub fn format_records(&self) -> Vec<Vec<u8>> {
        self.formats
            .iter()
            .enumerate()
            .map(|(i, code)| {
                let (flags, chars) = encode(code);
                let mut data = Vec::with_capacity(5 + chars.len());
                data.extend_from_slice(&(FIRST_FORMAT_ID + i as u16).to_le_bytes());
                data.extend_from_slice(&(code.encode_utf16().count() as u16).to_le_bytes());
                data.push(flags);
                data.extend_from_slice(&chars);
                data
            })
            .collect()
    }

    /// The custom XF records, data only, each 20 bytes, following the layout of `Writer\Xls\Xf`.
    pub fn xf_records(&self) -> Vec<Vec<u8>> {
        self.xfs
            .iter()
            .map(|x| {
                let font = Styles::biff_font(x.font);
                let [left, right, top, bottom] = x.sides;
                let fill_style: u32 = if x.fill.is_some() { 1 } else { 0 };
                let border_used = x.sides.iter().any(|s| s.line != 0);
                let used: u8 = u8::from(x.format != 0) << 2
                    | u8::from(font != 0) << 3
                    | u8::from(x.wrap) << 4
                    | u8::from(border_used) << 5
                    | u8::from(x.fill.is_some()) << 6
                    | 0x80; // the locked protection attribute, which PhpSpreadsheet always sets
                let align = x.horizontal | (u8::from(x.wrap) << 3);
                let border1: u32 = u32::from(left.line)
                    | u32::from(right.line) << 4
                    | u32::from(top.line) << 8
                    | u32::from(bottom.line) << 12
                    | u32::from(left.colour) << 16
                    | u32::from(right.colour) << 23;
                let border2: u32 = u32::from(top.colour)
                    | u32::from(bottom.colour) << 7
                    | fill_style << 26;
                let icv: u16 = u16::from(x.fill.unwrap_or(DEFAULT_FG)) | (DEFAULT_BG << 7);
                let mut data = Vec::with_capacity(20);
                data.extend_from_slice(&font.to_le_bytes());
                data.extend_from_slice(&x.format.to_le_bytes());
                data.extend_from_slice(&0x0001u16.to_le_bytes()); // locked, parent style 0
                data.extend_from_slice(&[align, 0, 0, used]); // alignment, rotation, indent, used attributes
                data.extend_from_slice(&border1.to_le_bytes());
                data.extend_from_slice(&border2.to_le_bytes());
                data.extend_from_slice(&icv.to_le_bytes());
                data
            })
            .collect()
    }

    /// The PALETTE record, data only: the number of entries, then each as RGB and a zero byte.
    pub fn palette_record(&self) -> Vec<u8> {
        let mut data = Vec::with_capacity(2 + 4 * self.palette.len());
        data.extend_from_slice(&(self.palette.len() as u16).to_le_bytes());
        for [r, g, b] in self.palette {
            data.extend_from_slice(&[r, g, b, 0]);
        }
        data
    }
}

/// The BIFF line code of a border (`Style\CellBorder::BORDER_MAP`).
fn border_code(line: BorderLine) -> u8 {
    match line {
        BorderLine::None => 0,
        BorderLine::Thin => 1,
        BorderLine::Medium => 2,
        BorderLine::Dashed => 3,
        BorderLine::Dotted => 4,
        BorderLine::Thick => 5,
        BorderLine::Double => 6,
        BorderLine::Hair => 7,
        BorderLine::MediumDashed => 8,
        BorderLine::DashDot => 9,
        BorderLine::MediumDashDot => 10,
        BorderLine::DashDotDot => 11,
        BorderLine::MediumDashDotDot => 12,
        BorderLine::SlantDashDot => 13,
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::style::{CellStyle, Edge};

    #[test]
    fn a_plain_cell_uses_the_default_xf() {
        let mut styles = Styles::new();
        assert_eq!(styles.xf_for(&CellStyle::default(), None).unwrap(), CELL_XF);
        assert_eq!(styles.xf_for(&CellStyle::default(), Some("General")).unwrap(), CELL_XF);
        assert!(styles.xf_records().is_empty());
    }

    #[test]
    fn a_bold_red_cell_gets_one_font_and_one_xf() {
        let mut styles = Styles::new();
        let style = CellStyle { bold: Some(true), font_color: Some(0xFF0000), ..Default::default() };
        assert_eq!(styles.xf_for(&style, None).unwrap(), FIRST_CUSTOM_XF);
        assert_eq!(styles.xf_for(&style, None).unwrap(), FIRST_CUSTOM_XF, "the same style reuses its XF");
        let fonts = styles.font_records();
        assert_eq!(fonts.len(), 5, "slots 0 to 4, with the default font in slot 4");
        let bold = &fonts[1];
        assert_eq!(u16::from_le_bytes([bold[6], bold[7]]), 700, "weight of a bold font");
        assert_eq!(u16::from_le_bytes([bold[4], bold[5]]), 10, "red is palette slot 10 (0x0A), reused from the default");
    }

    #[test]
    fn custom_formats_start_at_164_and_repeat_per_code() {
        let mut styles = Styles::new();
        assert_eq!(styles.xf_for(&CellStyle::default(), Some("0.00")).unwrap(), FIRST_CUSTOM_XF);
        assert_eq!(styles.xf_for(&CellStyle::default(), Some("#,##0")).unwrap(), FIRST_CUSTOM_XF + 1);
        let formats = styles.format_records();
        assert_eq!(formats.len(), 2);
        assert_eq!(u16::from_le_bytes([formats[0][0], formats[0][1]]), FIRST_FORMAT_ID);
        assert_eq!(u16::from_le_bytes([formats[1][0], formats[1][1]]), FIRST_FORMAT_ID + 1);
    }

    #[test]
    fn a_thin_border_and_a_fill_are_in_the_xf() {
        let mut styles = Styles::new();
        let thin = Some(Edge { line: Some(BorderLine::Thin), color: Some(0x00FF00) });
        let mut style = CellStyle { fill_color: Some(0x123456), ..Default::default() };
        style.borders.left = thin;
        style.borders.top = thin;
        styles.xf_for(&style, None).unwrap();
        let xf = &styles.xf_records()[0];
        assert_eq!(xf.len(), 20);
        let border1 = u32::from_le_bytes([xf[10], xf[11], xf[12], xf[13]]);
        assert_eq!(border1 & 0xF, 1, "left line is thin");
        assert_eq!((border1 >> 8) & 0xF, 1, "top line is thin");
        let icv = u16::from_le_bytes([xf[18], xf[19]]);
        assert_eq!(icv & 0x7F, 10, "a custom fill takes the first slot no cell uses (8 and 9 are black and white)");
    }

    #[test]
    fn colours_already_in_the_palette_are_reused() {
        let mut styles = Styles::new();
        assert_eq!(styles.colour(0x000000).unwrap(), 8, "black is palette slot 8");
        assert_eq!(styles.colour(0xFFFFFF).unwrap(), 9, "white is palette slot 9");
        assert_eq!(styles.colour(0x123456).unwrap(), 10, "a custom colour takes a slot no cell uses, not black at 8");
        assert_eq!(styles.colour(0x000000).unwrap(), 8, "black keeps its slot");
    }
}
