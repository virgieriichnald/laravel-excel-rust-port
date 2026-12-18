//! Drawings (`WithDrawings`): images placed on a sheet, as PhpSpreadsheet's `BaseDrawing` objects.
//! Only XLSX writes them (PhpSpreadsheet's HTML and CSV writers leave them out too).

/// One image on the sheet. Offsets and sizes are in pixels, as PhpSpreadsheet's `Drawing` takes them.
#[derive(Debug, Clone, PartialEq)]
pub struct Drawing {
    /// A local image file (PNG, JPEG, GIF, BMP, TIFF, ... as `rust_xlsxwriter` reads them).
    pub path: String,
    /// The cell the image is anchored to, e.g. `"B2"`.
    pub coordinates: String,
    /// Offset from the top-left corner of that cell.
    pub offset_x: u32,
    pub offset_y: u32,
    /// Width and height. Only one given: the other follows the image's aspect ratio. Both given:
    /// used as they are. Neither: the image's own size.
    pub width: Option<u32>,
    pub height: Option<u32>,
}
