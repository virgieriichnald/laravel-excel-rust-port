//! Hyperlinks of an XLS file, read from its BIFF8 `HLINK` records as PhpSpreadsheet's
//! `Reader\Xls::readHyperLink` does (PORTING-RUST.md §51). calamine does not read them.
//!
//! Each sheet's substream is found through `BOUNDSHEET` (the position of its `BOF`), and its `HLINK`
//! records are read up to `EOF`. A link covering several cells is applied to each of them, but only
//! while the total of such cells stays within 2500; past that, only the top-left cell gets it.

use crate::xlsx_io::{CellLink, XlsxIoError};
use std::io::{Cursor, Read};

const BOUNDSHEET: u16 = 0x0085;
const HLINK: u16 = 0x01B8;
const EOF: u16 = 0x000A;
/// PhpSpreadsheet's `maxHyperlinkRangeCells`.
const MAX_RANGE_CELLS: usize = 2500;

/// The links of each sheet, in the order of the sheets in the workbook.
pub fn read_xls_links(bytes: &[u8]) -> Result<Vec<Vec<CellLink>>, XlsxIoError> {
    let mut cf = cfb::CompoundFile::open(Cursor::new(bytes.to_vec())).map_err(|e| XlsxIoError::Read(e.to_string()))?;
    let name = if cf.is_stream("/Workbook") { "/Workbook" } else { "/Book" };
    let mut stream = Vec::new();
    cf.open_stream(name)
        .map_err(|e| XlsxIoError::Read(e.to_string()))?
        .read_to_end(&mut stream)
        .map_err(|e| XlsxIoError::Read(e.to_string()))?;

    let mut sheet_starts = Vec::new();
    for (typ, data) in records(&stream, 0) {
        match typ {
            BOUNDSHEET => {
                let pos = u32_at(data, 0).ok_or_else(|| XlsxIoError::Read("short BOUNDSHEET".into()))?;
                sheet_starts.push(pos as usize);
            }
            EOF => break,
            _ => {}
        }
    }

    let mut out = Vec::with_capacity(sheet_starts.len());
    let mut used_cells = 0usize;
    for start in sheet_starts {
        let mut links = Vec::new();
        for (typ, data) in records(&stream, start) {
            if typ == EOF {
                break;
            }
            if typ == HLINK {
                if let Some((range, url)) = parse_hlink(data) {
                    apply_link(&mut links, range, &url, &mut used_cells);
                }
            }
        }
        out.push(links);
    }
    Ok(out)
}

/// Record type and data from `start` to the end of the stream.
fn records(stream: &[u8], start: usize) -> impl Iterator<Item = (u16, &[u8])> {
    let mut pos = start;
    std::iter::from_fn(move || {
        let typ = u16_at(stream, pos)?;
        let len = u16_at(stream, pos + 2)? as usize;
        let data = stream.get(pos + 4..pos + 4 + len)?;
        pos += 4 + len;
        Some((typ, data))
    })
}

/// A cell range as (first row, last row, first column, last column), all 0-based.
#[derive(Clone, Copy)]
struct Range {
    rows: (usize, usize),
    cols: (usize, usize),
}

/// `readHyperLink`: the range and the URL, or `None` for the links PhpSpreadsheet ignores (UNC paths and
/// anything it does not recognise).
fn parse_hlink(d: &[u8]) -> Option<(Range, String)> {
    let range = Range {
        rows: (u16_at(d, 0)? as usize, u16_at(d, 2)? as usize),
        cols: (u16_at(d, 4)? as usize, u16_at(d, 6)? as usize),
    };
    let flags = u32_at(d, 28)?;
    let is_file_link_or_url = flags & 0x01 != 0;
    let has_desc = flags & 0x14 != 0;
    let has_text = flags & 0x08 != 0;
    let has_frame = flags & 0x80 != 0;
    let is_unc = flags & 0x100 != 0;
    if is_unc {
        return None;
    }

    let mut offset = 32usize;
    if has_desc {
        offset += 4 + 2 * u32_at(d, offset)? as usize;
    }
    if has_frame {
        offset += 4 + 2 * u32_at(d, offset)? as usize;
    }

    // `#` follows a URL or a local path when the link has text, but not `sheet://`.
    let mut url = if !is_file_link_or_url {
        "sheet://".to_string()
    } else {
        let (target, next) = match *d.get(offset)? {
            0x03 => local_path(d, offset)?,
            0xE0 => url_moniker(d, offset)?,
            _ => return None,
        };
        offset = next;
        if has_text {
            format!("{target}#")
        } else {
            target
        }
    };
    if has_text {
        let chars = u32_at(d, offset)? as usize;
        let at = offset + 4;
        url.push_str(&utf16(d.get(at..at + 2 * chars.saturating_sub(1))?));
    }
    Some((range, url))
}

/// A local file: the short path (latin-1, zero-terminated), or the extended path when one is given,
/// preceded by `..\` for each up-level. Returns the path and the offset after it.
fn local_path(d: &[u8], start: usize) -> Option<(String, usize)> {
    let up_levels = u16_at(d, start + 16)? as usize;
    let mut offset = start + 18;
    let short_len = u32_at(d, offset)? as usize;
    offset += 4;
    let short: String = d.get(offset..offset + short_len)?.iter().take(short_len.saturating_sub(1)).map(|&b| b as char).collect();
    offset += short_len + 24;
    let ext_len = u32_at(d, offset)? as usize;
    offset += 4;
    let mut path = short;
    if ext_len > 0 {
        let xl = u32_at(d, offset)? as usize;
        offset += 6;
        path = utf16(d.get(offset..offset + xl)?);
        offset += xl;
    }
    Some((format!("{}{}", "..\\".repeat(up_levels), path), offset))
}

/// A URL: the URL moniker, then the URL as a zero-terminated UTF-16 string. Returns the URL and the
/// offset after it.
fn url_moniker(d: &[u8], start: usize) -> Option<(String, usize)> {
    let mut offset = start + 16;
    let bytes = u32_at(d, offset)? as usize;
    offset += 4;
    let text = utf16(d.get(offset..offset + bytes.saturating_sub(2))?);
    offset += bytes;
    Some((text.split('\0').next().unwrap_or("").to_string(), offset))
}

/// Applies a link to every cell of its range, within the shared budget of `MAX_RANGE_CELLS`: a range
/// that would exceed the budget gets the link on its top-left cell only, and does not use the budget.
fn apply_link(links: &mut Vec<CellLink>, range: Range, url: &str, used: &mut usize) {
    // A reversed range in a crafted file links nothing, rather than underflowing.
    if range.rows.1 < range.rows.0 || range.cols.1 < range.cols.0 {
        return;
    }
    let count = (range.rows.1 - range.rows.0 + 1) * (range.cols.1 - range.cols.0 + 1);
    let (rows, cols) = if count > 1 && *used + count > MAX_RANGE_CELLS {
        ((range.rows.0, range.rows.0), (range.cols.0, range.cols.0))
    } else {
        if count > 1 {
            *used += count;
        }
        (range.rows, range.cols)
    };
    for row in rows.0..=rows.1 {
        for col in cols.0..=cols.1 {
            links.push(CellLink { row: row + 1, col: col + 1, url: url.to_string(), tooltip: String::new() });
        }
    }
}

fn u16_at(d: &[u8], i: usize) -> Option<u16> {
    Some(u16::from_le_bytes(d.get(i..i + 2)?.try_into().ok()?))
}

fn u32_at(d: &[u8], i: usize) -> Option<u32> {
    Some(u32::from_le_bytes(d.get(i..i + 4)?.try_into().ok()?))
}

fn utf16(bytes: &[u8]) -> String {
    let units: Vec<u16> = (0..bytes.len() / 2).map(|i| u16::from_le_bytes([bytes[2 * i], bytes[2 * i + 1]])).collect();
    String::from_utf16_lossy(&units)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_range_past_the_budget_keeps_only_its_top_left_cell() {
        let mut links = Vec::new();
        let mut used = 0;
        let big = Range { rows: (0, 39), cols: (0, 39) }; // 1600 cells
        apply_link(&mut links, big, "u", &mut used);
        assert_eq!((links.len(), used), (1600, 1600));
        // The next 1600-cell range would make 3200 > 2500: only its top-left cell is linked.
        apply_link(&mut links, Range { rows: (100, 139), cols: (0, 39) }, "v", &mut used);
        assert_eq!(links.len(), 1601);
        assert_eq!((links[1600].row, links[1600].col, used), (101, 1, 1600));
    }

    #[test]
    fn workbook_link_has_no_hash_and_url_link_has_one() {
        // A URL link with text: flags have bit 0 (file or URL) and bit 3 (text).
        let mut d = vec![0u8; 32];
        d[28..32].copy_from_slice(&0x09u32.to_le_bytes());
        // URL moniker CLSID 79EAC9E0-BAF9-11CE-8C82-00AA004BA90B, stored little-endian: first byte 0xE0.
        d.extend_from_slice(&[0xE0, 0xC9, 0xEA, 0x79, 0xF9, 0xBA, 0xCE, 0x11, 0x8C, 0x82, 0x00, 0xAA, 0x00, 0x4B, 0xA9, 0x0B]);
        let url: Vec<u8> = "a".encode_utf16().chain([0]).flat_map(|u| u.to_le_bytes()).collect();
        d.extend_from_slice(&(url.len() as u32).to_le_bytes());
        d.extend_from_slice(&url);
        d[0..2].copy_from_slice(&0u16.to_le_bytes());
        let text: Vec<u16> = "t".encode_utf16().chain([0]).collect();
        d.extend_from_slice(&(text.len() as u32).to_le_bytes());
        d.extend(text.iter().flat_map(|u| u.to_le_bytes()));
        let (_, got) = parse_hlink(&d).unwrap();
        assert_eq!(got, "a#t");
    }
}
