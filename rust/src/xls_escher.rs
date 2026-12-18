//! Pictures in XLS exports: the Escher drawing records (`MSODRAWINGGROUP`, `MSODRAWING`, `OBJ`) that
//! PhpSpreadsheet's `Writer\Xls\Escher`, `Writer\Xls\Workbook::buildWorkbookEscher` and
//! `Writer\Xls\Worksheet::writeMsoDrawing` write, with the anchors of `Shared\Xls::oneAnchor2twoAnchor`
//! (PORTING-RUST.md §66). Only PNG and JPEG pictures are written: the bytes of the file go into the blip.

use std::collections::HashMap;

/// `MSODRAWINGGROUP`: the workbook's drawing group, written after the defined names.
pub const MSODRAWINGGROUP: u16 = 0x00EB;
/// `MSODRAWING`: one part of a sheet's drawing; each picture has its own part.
pub const MSODRAWING: u16 = 0x00EC;
/// `OBJ`: the object record of one picture, written after its `MSODRAWING` part.
pub const OBJ: u16 = 0x005D;

/// Pixel width of a column that has no explicit width: Calibri 11, 64 pixels.
const DEFAULT_COLUMN_PIXELS: f64 = 64.0;
/// Pixel height of a row: Calibri 11 has a 15 point row, which is 20 pixels.
const ROW_PIXELS: f64 = 20.0;
/// Calibri 11's column width in characters for 64 pixels (`Shared\Font::DEFAULT_COLUMN_WIDTHS`).
const CALIBRI_11_WIDTH: f64 = 9.140625;

/// The blip type of a picture, as the BSE records name it.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Blip {
    Png,
    Jpeg,
}

/// A picture's two-cell anchor, in the units of the `ClientAnchor` record: columns and rows are 0-based,
/// offsets are in 1/1024 of a column width and 1/256 of a row height.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Anchor {
    pub col1: u16,
    pub dx1: u16,
    pub row1: u16,
    pub dy1: u16,
    pub col2: u16,
    pub dx2: u16,
    pub row2: u16,
    pub dy2: u16,
}

/// One picture of a sheet, ready to be written: the file's bytes, its blip type and its anchor.
#[derive(Debug, Clone, PartialEq)]
pub struct Picture {
    pub blip: Blip,
    pub data: Vec<u8>,
    pub anchor: Anchor,
}

/// The blip type of an image file, from its signature. Other formats are not written to XLS.
pub fn blip_of(data: &[u8]) -> Option<Blip> {
    if data.starts_with(&[0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A]) {
        Some(Blip::Png)
    } else if data.starts_with(&[0xFF, 0xD8, 0xFF]) {
        Some(Blip::Jpeg)
    } else {
        None
    }
}

/// Pixel width of column `col` (1-based), as `Shared\Xls::sizeCol` gives it for Calibri 11.
fn column_pixels(widths: &HashMap<usize, f64>, col: usize) -> f64 {
    match widths.get(&col) {
        Some(w) => (w * DEFAULT_COLUMN_PIXELS / CALIBRI_11_WIDTH).round(),
        None => DEFAULT_COLUMN_PIXELS,
    }
}

/// The two-cell anchor of a picture that starts at `coordinates` (1-based row and column) with the offset
/// and size in pixels, as `Shared\Xls::oneAnchor2twoAnchor` computes it. A picture that starts or ends in a
/// zero-width column is an error: PhpSpreadsheet has no anchor for it.
pub fn anchor(
    widths: &HashMap<usize, f64>,
    (row, col): (usize, usize),
    (offset_x, offset_y): (u32, u32),
    (width, height): (u32, u32),
) -> Result<Anchor, String> {
    let mut x1 = offset_x as f64;
    let mut y1 = offset_y as f64;
    // An offset beyond its cell is reset to zero.
    if x1 >= column_pixels(widths, col) {
        x1 = 0.0;
    }
    if y1 >= ROW_PIXELS {
        y1 = 0.0;
    }
    // The picture's extent past its first cell, then the cells it covers.
    let mut w = width as f64 + x1 - 1.0;
    let mut h = height as f64 + y1 - 1.0;
    let mut col_end = col;
    while w >= column_pixels(widths, col_end) {
        w -= column_pixels(widths, col_end);
        col_end += 1;
    }
    let mut row_end = row;
    while h >= ROW_PIXELS {
        h -= ROW_PIXELS;
        row_end += 1;
    }
    if column_pixels(widths, col) == 0.0 || column_pixels(widths, col_end) == 0.0 {
        return Err("a picture starts or ends in a hidden column".to_string());
    }
    // Offsets are the fraction of their cell, in the units of the record.
    let dx1 = x1 / column_pixels(widths, col) * 1024.0;
    let dy1 = y1 / ROW_PIXELS * 256.0;
    let dx2 = (w + 1.0) / column_pixels(widths, col_end) * 1024.0;
    let dy2 = (h + 1.0) / ROW_PIXELS * 256.0;
    Ok(Anchor {
        col1: (col - 1) as u16,
        dx1: dx1 as u16,
        row1: (row - 1) as u16,
        dy1: dy1 as u16,
        col2: (col_end - 1) as u16,
        dx2: dx2 as u16,
        row2: (row_end - 1) as u16,
        dy2: dy2 as u16,
    })
}

/// One Escher atom: the 8-byte header (version and instance, record type, length) and its body.
fn atom(version: u16, instance: u16, typ: u16, body: &[u8]) -> Vec<u8> {
    let mut out = Vec::with_capacity(8 + body.len());
    out.extend_from_slice(&((version & 0xF) | (instance << 4)).to_le_bytes());
    out.extend_from_slice(&typ.to_le_bytes());
    out.extend_from_slice(&(body.len() as u32).to_le_bytes());
    out.extend_from_slice(body);
    out
}

/// An Escher container: an atom whose version is 0xF and whose body is its children.
fn container(instance: u16, typ: u16, children: &[u8]) -> Vec<u8> {
    atom(0xF, instance, typ, children)
}

/// The shape-group record of a sheet's drawing: the group shape (`0x0400`-style id for the sheet) and its
/// flags, `Writer\Xls\Escher` `SpContainer` for the group.
fn group_shape(sheet_no: usize) -> Vec<u8> {
    let spgr = atom(1, 0, 0xF009, &[0; 16]);
    let mut sp = Vec::with_capacity(8);
    sp.extend_from_slice(&((sheet_no as u32) << 10).to_le_bytes());
    sp.extend_from_slice(&0x05u32.to_le_bytes());
    let mut children = spgr;
    children.extend(atom(2, 0, 0xF00A, &sp));
    container(0, 0xF004, &children)
}

/// The shape of one picture: its id and flags, the blip index in its `Opt`, its anchor and client data.
fn picture_shape(sheet_no: usize, index: usize, blip_index: u32, anchor: &Anchor) -> Vec<u8> {
    let mut sp = Vec::with_capacity(8);
    sp.extend_from_slice(&(((sheet_no as u32) << 10) | index as u32).to_le_bytes());
    sp.extend_from_slice(&0x0A00u32.to_le_bytes()); // fHaveAnchor and fHaveSpt
    let mut opt = Vec::with_capacity(6);
    opt.extend_from_slice(&0x4104u16.to_le_bytes()); // the BLIP index property
    opt.extend_from_slice(&blip_index.to_le_bytes());
    let mut client_anchor = Vec::with_capacity(18);
    client_anchor.extend_from_slice(&2u16.to_le_bytes()); // move with the cells
    for v in [anchor.col1, anchor.dx1, anchor.row1, anchor.dy1, anchor.col2, anchor.dx2, anchor.row2, anchor.dy2] {
        client_anchor.extend_from_slice(&v.to_le_bytes());
    }
    let mut children = atom(2, 75, 0xF00A, &sp); // instance 75: a picture frame
    children.extend(atom(3, 1, 0xF00B, &opt));
    children.extend(atom(0, 0, 0xF010, &client_anchor));
    children.extend(atom(0, 0, 0xF011, &[]));
    container(0, 0xF004, &children)
}

/// The BSE record of one picture and the blip it holds: the file's bytes with their UID and tag.
fn bse(picture: &Picture) -> Vec<u8> {
    let (blip_instance, blip_type) = match picture.blip {
        Blip::Png => (0x6E0, 0xF01E),
        Blip::Jpeg => (0x46A, 0xF01D),
    };
    let mut blip_body = vec![0u8; 16]; // rgbUid1
    blip_body.push(0xFF); // tag
    blip_body.extend_from_slice(&picture.data);
    let blip = atom(0, blip_instance, blip_type, &blip_body);
    let type_code = match picture.blip {
        Blip::Png => 6u8,
        Blip::Jpeg => 5u8,
    };
    let mut body = vec![type_code, type_code]; // btWin32, btMacOS
    body.extend_from_slice(&[0u8; 16]); // rgbUid
    body.extend_from_slice(&0u16.to_le_bytes()); // tag
    body.extend_from_slice(&(blip.len() as u32).to_le_bytes()); // size
    body.extend_from_slice(&1u32.to_le_bytes()); // cRef
    body.extend_from_slice(&0u32.to_le_bytes()); // foDelay
    body.extend_from_slice(&[0, 0, 0, 0]); // unused1, cbName, unused2, unused3
    body.extend(blip);
    atom(2, u16::from(type_code), 0xF007, &body)
}

/// The `OBJ` record of picture `id` (1-based within its sheet): a picture object with the picture's id.
fn obj(id: u16) -> Vec<u8> {
    let mut out = Vec::with_capacity(26);
    out.extend_from_slice(&0x0015u16.to_le_bytes()); // ftCmo
    out.extend_from_slice(&0x0012u16.to_le_bytes());
    out.extend_from_slice(&0x0008u16.to_le_bytes()); // object type: picture
    out.extend_from_slice(&id.to_le_bytes());
    out.extend_from_slice(&0x6011u16.to_le_bytes()); // option flags
    out.extend_from_slice(&[0u8; 12]); // reserved
    out.extend_from_slice(&[0, 0, 0, 0]); // ftEnd
    out
}

/// The drawing records of the workbook: the `MSODRAWINGGROUP` body (absent without pictures), and for each
/// sheet the `MSODRAWING` and `OBJ` bodies in the order they are written: one pair per picture.
#[derive(Debug, Default, PartialEq)]
pub struct DrawingRecords {
    pub group: Option<Vec<u8>>,
    pub sheets: Vec<Vec<(Vec<u8>, Vec<u8>)>>,
}

/// Builds the drawing records of every sheet, numbered as the workbook numbers them (`sheets[i]` is sheet
/// `i + 1`). Blip indexes and drawing ids count the pictures and the sheets that have pictures, in order.
pub fn drawing_records(sheets: &[&[Picture]]) -> DrawingRecords {
    let total: usize = sheets.iter().map(|s| s.len()).sum();
    if total == 0 {
        return DrawingRecords { group: None, sheets: vec![Vec::new(); sheets.len()] };
    }
    let mut bses = Vec::new();
    let mut idcls = Vec::new();
    let mut max_sp_id: u32 = 0;
    let mut shapes_total = 0u32;
    let mut drawings = 0u32;
    let mut out_sheets = Vec::with_capacity(sheets.len());
    for (i, pictures) in sheets.iter().enumerate() {
        let sheet_no = i + 1;
        if pictures.is_empty() {
            out_sheets.push(Vec::new());
            continue;
        }
        drawings += 1;
        let dg_id = drawings;
        let shapes = pictures.len() as u32;
        shapes_total += shapes + 1; // with the group shape
        idcls.push((dg_id, shapes + 1));
        max_sp_id = max_sp_id.max(((sheet_no as u32) << 10) | shapes);
        // The drawing: its Dg atom and the group shape, then one shape per picture.
        let mut spgr_body = group_shape(sheet_no);
        // Offsets of the picture shapes inside the DgContainer: its header, the Dg atom (16 bytes), and the
        // SpgrContainer header come before the group shape.
        let prefix = 8 + 16 + 8;
        let mut starts = Vec::with_capacity(pictures.len());
        // Blip indexes count from the first picture of the workbook, so they follow the BSE order.
        let first_blip = bses.len() as u32;
        for (k, picture) in pictures.iter().enumerate() {
            starts.push(prefix + spgr_body.len());
            spgr_body.extend(picture_shape(sheet_no, k + 1, first_blip + k as u32 + 1, &picture.anchor));
        }
        let mut dg_body = Vec::with_capacity(8);
        dg_body.extend_from_slice(&(shapes + 1).to_le_bytes());
        dg_body.extend_from_slice(&(((sheet_no as u32) << 10) | shapes).to_le_bytes());
        let mut dg_children = atom(0, dg_id as u16, 0xF008, &dg_body);
        dg_children.extend(container(0, 0xF003, &spgr_body));
        let full = container(0, 0xF002, &dg_children);
        // The parts: from the drawing's start up to the first picture, then one part per picture.
        let mut bounds = starts.clone();
        bounds.push(full.len());
        let mut parts = Vec::with_capacity(pictures.len());
        for k in 0..pictures.len() {
            let from = if k == 0 { 0 } else { bounds[k] };
            let to = bounds[k + 1];
            parts.push((full[from..to].to_vec(), obj(k as u16 + 1)));
        }
        for picture in pictures.iter() {
            bses.push(bse(picture));
        }
        out_sheets.push(parts);
    }
    // The workbook's drawing group: the DGG with its ids and the BSE store.
    let mut dgg_body = Vec::new();
    dgg_body.extend_from_slice(&(max_sp_id + 1).to_le_bytes());
    dgg_body.extend_from_slice(&(drawings + 1).to_le_bytes());
    dgg_body.extend_from_slice(&shapes_total.to_le_bytes());
    dgg_body.extend_from_slice(&drawings.to_le_bytes());
    for (dg_id, max) in idcls {
        dgg_body.extend_from_slice(&dg_id.to_le_bytes());
        dgg_body.extend_from_slice(&max.to_le_bytes());
    }
    let mut store = Vec::new();
    for b in &bses {
        store.extend_from_slice(b);
    }
    let bstore = container(total as u16, 0xF001, &store);
    let mut dgg_children = atom(0, 0, 0xF006, &dgg_body);
    dgg_children.extend(bstore);
    DrawingRecords { group: Some(container(0, 0xF000, &dgg_children)), sheets: out_sheets }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn picture(data: &[u8], anchor: Anchor) -> Picture {
        Picture { blip: blip_of(data).unwrap(), data: data.to_vec(), anchor }
    }

    fn png_bytes() -> Vec<u8> {
        let mut data = vec![0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A];
        data.extend_from_slice(&[1, 2, 3]);
        data
    }

    #[test]
    fn anchor_of_a_picture_in_default_cells_matches_phpspreadsheet() {
        // A 40x40 picture at B2 ends 40 pixels into its 64 pixel column (640/1024) and 1 row high.
        let a = anchor(&HashMap::new(), (2, 2), (0, 0), (40, 40)).unwrap();
        assert_eq!(a, Anchor { col1: 1, dx1: 0, row1: 1, dy1: 0, col2: 1, dx2: 640, row2: 2, dy2: 256 });
        // A 64x64 picture at D5: exactly one column wide (1024) and 3 pixels into the eighth row (51).
        let b = anchor(&HashMap::new(), (5, 4), (0, 0), (64, 64)).unwrap();
        assert_eq!(b, Anchor { col1: 3, dx1: 0, row1: 4, dy1: 0, col2: 3, dx2: 1024, row2: 7, dy2: 51 });
    }

    #[test]
    fn explicit_column_width_changes_the_anchor() {
        // Width 20 characters is 140 pixels in Calibri 11 (20 * 64 / 9.140625, rounded).
        let widths: HashMap<usize, f64> = [(2, 20.0)].into_iter().collect();
        let a = anchor(&widths, (1, 1), (0, 0), (150, 10)).unwrap();
        assert_eq!((a.col2, a.dx2), (1, 629));
    }

    #[test]
    fn offsets_past_their_cell_are_reset_to_zero() {
        let a = anchor(&HashMap::new(), (1, 1), (100, 30), (10, 10)).unwrap();
        assert_eq!((a.dx1, a.dy1), (0, 0));
    }

    #[test]
    fn blip_type_follows_the_file_signature() {
        assert_eq!(blip_of(&png_bytes()), Some(Blip::Png));
        assert_eq!(blip_of(&[0xFF, 0xD8, 0xFF, 0xE0]), Some(Blip::Jpeg));
        assert_eq!(blip_of(b"GIF89a"), None);
    }

    #[test]
    fn no_pictures_means_no_drawing_records() {
        let empty: Vec<&[Picture]> = vec![&[], &[]];
        let records = drawing_records(&empty);
        assert_eq!(records.group, None);
        assert_eq!(records.sheets, vec![Vec::<(Vec<u8>, Vec<u8>)>::new(), Vec::new()]);
    }

    #[test]
    fn each_picture_gets_a_part_and_an_object_record() {
        let a = anchor(&HashMap::new(), (2, 2), (0, 0), (40, 40)).unwrap();
        let pictures = vec![picture(&png_bytes(), a), picture(&png_bytes(), a)];
        let records = drawing_records(&[&[], &pictures]);
        let parts = &records.sheets[1];
        assert_eq!(parts.len(), 2);
        // The object ids count the pictures of the sheet from 1.
        assert_eq!(parts[0].1, obj(1));
        assert_eq!(parts[1].1, obj(2));
        // The second part is one shape: its atom header and the 64-byte SpContainer, 72 bytes with its header.
        assert_eq!(parts[1].0.len(), 72);
        let group = records.group.unwrap();
        // The drawing group starts with the DggContainer header (type 0xF000).
        assert_eq!(u16::from_le_bytes([group[2], group[3]]), 0xF000);
    }

    #[test]
    fn blip_indexes_and_drawing_ids_count_across_sheets() {
        let a = anchor(&HashMap::new(), (1, 1), (0, 0), (10, 10)).unwrap();
        let one = vec![picture(&png_bytes(), a)];
        let records = drawing_records(&[&one, &[], &one]);
        // The second drawing is on the third sheet, with drawing id 2 and blip index 2 in its Opt.
        let third = &records.sheets[2][0].0;
        assert!(third.windows(6).any(|w| w == [0x04, 0x41, 2, 0, 0, 0]));
    }
}
