//! Primary worksheet display settings from BIFF8 Window2 and Scl.
use crate::CellCoord;
use std::collections::BTreeMap;

const WINDOW2: u16 = 0x023e;
const SCL: u16 = 0x00a0;
const PAGE_LAYOUT_VIEW: u16 = 0x088b;
const PAGE_BREAK_PREVIEW: u16 = 0x0800;

#[derive(Default)]
pub(super) struct WorksheetView {
    window: Option<Window>,
    scale: Option<u16>,
    duplicate_window: bool,
    zoom_unqualified: bool,
}

struct Window {
    flags: u16,
    first_row: u16,
    first_column: u16,
    grid_color: u16,
    preview_preset: u16,
    normal_preset: u16,
}

fn word(bytes: &[u8], offset: usize) -> u16 {
    u16::from_le_bytes([bytes[offset], bytes[offset + 1]])
}

fn scale_percent(bytes: &[u8]) -> Option<u16> {
    let [a, b, c, d] = bytes.try_into().ok()?;
    let numerator = u32::try_from(i16::from_le_bytes([a, b])).ok()?;
    let denominator = u32::try_from(i16::from_le_bytes([c, d])).ok()?;
    if denominator == 0 || 10 * numerator < denominator || numerator > 4 * denominator {
        return None;
    }
    // The two fractional net48 controls establish truncation of the percent.
    Some((100 * numerator / denominator) as u16)
}

fn diagnostic(sheet: &str, offset: usize, reason: &str) {
    eprintln!(
        "unimplemented-source-feature feature=worksheet-view sheet={sheet:?} offset={offset} \
         status=UNKNOWN_SOURCE_CONTEXT: {reason}"
    );
}

impl WorksheetView {
    pub(super) fn observe(&mut self, id: u16, data: &[u8], sheet: &str, offset: usize) {
        match id {
            WINDOW2 => {
                if self.window.is_some() {
                    self.duplicate_window = true;
                    diagnostic(sheet, offset, "duplicate primary Window2");
                    return;
                }
                if data.len() != 18 {
                    diagnostic(sheet, offset, "unqualified worksheet Window2 length");
                    return;
                }
                let window = Window {
                    flags: word(data, 0),
                    first_row: word(data, 2),
                    first_column: word(data, 4),
                    grid_color: word(data, 6),
                    preview_preset: word(data, 10),
                    normal_preset: word(data, 12),
                };
                if window.first_column >= 256 {
                    diagnostic(sheet, offset, "Window2 scroll column exceeds BIFF8 range");
                }
                if window.flags & 0x0020 == 0 && window.grid_color >= 64 {
                    diagnostic(sheet, offset, "unqualified custom gridline color index");
                }
                self.window = Some(window);
            }
            SCL => {
                let percent = scale_percent(data);
                if self.window.is_none() || self.scale.is_some() || percent.is_none() {
                    self.zoom_unqualified = true;
                    diagnostic(sheet, offset, "unqualified or unassociated Scl fraction");
                } else {
                    self.scale = percent;
                }
            }
            PAGE_LAYOUT_VIEW => {
                if data.len() != 16 || word(data, 0) != PAGE_LAYOUT_VIEW || word(data, 14) & 1 != 0
                {
                    self.zoom_unqualified = true;
                    diagnostic(
                        sheet,
                        offset,
                        "active or unqualified BIFF8 Page Layout view",
                    );
                } else if !matches!(word(data, 12), 0 | 100) || word(data, 14) & 6 != 2 {
                    diagnostic(sheet, offset, "non-default BIFF8 Page Layout settings");
                }
            }
            _ => {}
        }
    }

    pub(super) fn is_present(&self) -> bool {
        self.window.is_some() && !self.duplicate_window
    }

    pub(super) fn attributes(&self) -> BTreeMap<String, String> {
        let mut attrs = BTreeMap::new();
        let Some(window) = self.window.as_ref().filter(|_| !self.duplicate_window) else {
            return attrs;
        };
        for (name, bit, default) in [
            ("showFormulas", 0x0001, false),
            ("showGridLines", 0x0002, true),
            ("showRowColHeaders", 0x0004, true),
            ("showZeros", 0x0010, true),
            ("rightToLeft", 0x0040, false),
            ("showOutlineSymbols", 0x0080, true),
        ] {
            let value = window.flags & bit != 0;
            if value != default {
                attrs.insert(name.to_owned(), u8::from(value).to_string());
            }
        }
        if window.first_column < 256 {
            let first = CellCoord {
                row: u32::from(window.first_row) + 1,
                col: u32::from(window.first_column) + 1,
            };
            attrs.insert("topLeftCell".to_owned(), first.reference());
        }
        if window.flags & 0x0020 == 0 && window.grid_color < 64 {
            attrs.insert("defaultGridColor".to_owned(), "0".to_owned());
            attrs.insert("colorId".to_owned(), window.grid_color.to_string());
        }
        if self.zoom_unqualified {
            return attrs;
        }

        let current = self.scale.unwrap_or(100);
        let page_break = window.flags & PAGE_BREAK_PREVIEW != 0;
        let mut normal = current;
        let mut preview = window.preview_preset;
        if page_break {
            attrs.insert("view".to_owned(), "pageBreakPreview".to_owned());
            normal = window.normal_preset;
            if let Some(scale) = self.scale {
                preview = scale;
            }
        }
        for (name, zoom, implicit) in [
            ("zoomScale", current, 100),
            ("zoomScaleNormal", normal, 100),
            ("zoomScaleSheetLayoutView", preview, 60),
        ] {
            if (10..=400).contains(&zoom) && zoom != implicit {
                attrs.insert(name.to_owned(), zoom.to_string());
            }
        }
        attrs
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_source_origin_and_preserves_independent_page_break_zoom() {
        let mut view = WorksheetView::default();
        let window: Vec<_> = [0x09fcu16, 3, 3, 64, 0, 60, 113, 0, 0]
            .into_iter()
            .flat_map(u16::to_le_bytes)
            .collect();
        view.observe(WINDOW2, &window, "Data", 0);
        view.observe(SCL, &[2, 0, 3, 0], "Data", 22);
        let fields = view.attributes();
        assert_eq!(fields["topLeftCell"], "D4");
        assert_eq!(fields["rightToLeft"], "1");
        assert_eq!(fields["showGridLines"], "0");
        assert_eq!(fields["view"], "pageBreakPreview");
        assert_eq!(fields["zoomScale"], "66");
        assert_eq!(fields["zoomScaleNormal"], "113");
        assert_eq!(fields["zoomScaleSheetLayoutView"], "66");
        assert_eq!(scale_percent(&[5, 0, 8, 0]), Some(62));
        assert_eq!(scale_percent(&[5, 0, 0, 0]), None);
    }
}
