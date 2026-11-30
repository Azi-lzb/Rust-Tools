use crate::biff::{unicode, word, Position};
use crate::conditional::ConditionalFormats;
use crate::hyperlinks::Hyperlinks;
use crate::notes::Notes;
use crate::package::{escape_text, SHEET_NS};
use crate::protection::SheetProtection;
use crate::validation::Validations;
use crate::{auto_filter::AutoFilter, charts::Charts, pictures::Pictures};
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use rust_xlsxwriter::{Format, Worksheet};
use std::collections::{BTreeMap, BTreeSet};

#[derive(Default)]
pub struct Layout {
    pub pictures: Pictures,
    pub(super) pivot_views: Vec<crate::pivot_view::PivotView>,
    pub charts: Charts,
    pub conditional_formats: ConditionalFormats,
    pub auto_filter: AutoFilter,
    pub notes: Notes,
    pub validations: Validations,
    pub protection: SheetProtection,
    pub hyperlinks: Hyperlinks,
    pub vba_name: Option<String>,
    pub static_macro_sheet: bool,
    pub selected_tabs: Vec<bool>,
    pub tables: Vec<crate::tables::SheetTable>,
    pub cells: BTreeMap<Position, u16>,
    pub rich_labels: BTreeMap<Position, Vec<(Format, String)>>,
    pub phonetics: crate::phonetics::SheetPhonetics,
    pub blanks: BTreeSet<Position>,
    pub widths: BTreeMap<u16, u16>,
    pub default_width: Option<f64>,
    pub hide_zero_values: bool,
    columns: BTreeMap<u16, (bool, u16)>,
    pub(super) rows: BTreeMap<u16, (u16, bool, Option<u16>)>,
    pub(super) exact_row_heights: bool,
    pub(super) omit_default_page_setup: bool,
    default_height: Option<u16>,
    hide_unused_rows: bool,
    frozen: bool,
    pane: Option<(u16, u16, u16, u16)>,
    fit: bool,
    setup: Option<Setup>,
    header: String,
    footer: String,
    margins: [Option<f64>; 4],
    horizontal_center: bool,
    vertical_center: bool,
    gridlines: bool,
    headings: bool,
    horizontal_breaks: BTreeSet<u32>,
    vertical_breaks: BTreeSet<u32>,
    pub extended_header_footer: Option<ExtendedHeaderFooter>,
    pub tab_color: Option<String>,
}

struct Setup {
    paper: u16,
    scale: u16,
    first: u16,
    width: u16,
    height: u16,
    flags: u16,
    header: f64,
    footer: f64,
}

pub struct ExtendedHeaderFooter {
    flags: u16,
    alternate: [String; 4],
}

impl ExtendedHeaderFooter {
    pub fn read(data: &[u8]) -> Result<Self> {
        ensure!(
            data.len() >= 38 && word(data) == 0x089c,
            "unsupported BIFF HeaderFooter header"
        );
        ensure!(
            data[12..28] == [0; 16],
            "BIFF HeaderFooter belongs to a custom view"
        );
        let flags = word(&data[28..]);
        let counts = [30, 32, 34, 36].map(|index| usize::from(word(&data[index..])));
        let mut remaining = &data[38..];
        let mut alternate = std::array::from_fn(|_| String::new());
        for (index, count) in counts.into_iter().enumerate() {
            if count == 0 {
                continue;
            }
            ensure!(
                count <= 255 && flags & (1 << (index / 2)) != 0,
                "BIFF HeaderFooter count conflicts with page flags"
            );
            let header = remaining
                .get(..3)
                .context("truncated alternate header/footer text")?;
            ensure!(
                usize::from(word(header)) == count && header[2] <= 1,
                "invalid alternate header/footer text length or encoding"
            );
            let size = count * (usize::from(header[2]) + 1);
            let (text, rest) = remaining[3..]
                .split_at_checked(size)
                .context("truncated alternate header/footer text")?;
            alternate[index] = unicode(text, count, header[2])?;
            escape_text(&alternate[index])
                .context("invalid XML character in alternate header/footer")?;
            remaining = rest;
        }
        ensure!(
            remaining.is_empty(),
            "unexpected alternate header/footer data"
        );
        Ok(Self { flags, alternate })
    }

    pub fn remove_unsupported_images(&mut self) -> usize {
        self.alternate
            .iter_mut()
            .map(|text| {
                let mut chars = text.chars().peekable();
                let mut cleaned = String::new();
                let mut removed = 0;
                while let Some(ch) = chars.next() {
                    if ch == '&' && chars.next_if_eq(&'"').is_some() {
                        cleaned.push_str("&\"");
                        for ch in chars.by_ref() {
                            cleaned.push(ch);
                            if ch == '"' {
                                break;
                            }
                        }
                        continue;
                    }
                    if ch == '&' && chars.next_if_eq(&'G').is_some() {
                        removed += 1;
                        continue;
                    }
                    cleaned.push(ch);
                    if ch == '&' && chars.next_if_eq(&'&').is_some() {
                        cleaned.push('&');
                    }
                }
                *text = cleaned;
                removed
            })
            .sum()
    }

    pub fn insert_xml(&self, xml: &mut String) -> Result<()> {
        let mut header = format!(
            r#"<headerFooter differentOddEven="{}" differentFirst="{}" scaleWithDoc="{}" alignWithMargins="{}">"#,
            self.flags & 1,
            (self.flags >> 1) & 1,
            (self.flags >> 2) & 1,
            (self.flags >> 3) & 1
        );
        let document = Document::parse(xml)?;
        let root = document.root_element();
        let existing = root
            .children()
            .find(|node| node.has_tag_name((SHEET_NS, "headerFooter")));
        if let Some(existing) = existing {
            for node in existing.children().filter(|node| node.is_element()) {
                ensure!(
                    matches!(node.tag_name().name(), "oddHeader" | "oddFooter"),
                    "unexpected generated alternate header/footer"
                );
                header.push_str(&xml[node.range()]);
            }
        }
        for (index, (name, text)) in ["evenHeader", "evenFooter", "firstHeader", "firstFooter"]
            .into_iter()
            .zip(&self.alternate)
            .enumerate()
        {
            if self.flags & (1 << (index / 2)) != 0 {
                if text.is_empty() {
                    header.push_str(&format!("<{name}/>"));
                } else {
                    header.push_str(&format!(
                        "<{name}>{}</{name}>",
                        escape_text(&sectioned(text))?
                    ));
                }
            }
        }
        header.push_str("</headerFooter>");
        if let Some(existing) = existing {
            let range = existing.range();
            xml.replace_range(range, &header);
        } else {
            let position = root
                .children()
                .find(|node| {
                    matches!(
                        node.tag_name().name(),
                        "rowBreaks"
                            | "colBreaks"
                            | "customProperties"
                            | "cellWatches"
                            | "ignoredErrors"
                            | "smartTags"
                            | "drawing"
                            | "legacyDrawing"
                            | "legacyDrawingHF"
                            | "picture"
                            | "oleObjects"
                            | "controls"
                            | "webPublishItems"
                            | "tableParts"
                            | "extLst"
                    )
                })
                .map(|node| node.range().start)
                .or_else(|| xml.rfind("</worksheet>"))
                .context("missing header/footer insertion point")?;
            xml.insert_str(position, &header);
        }
        Ok(())
    }
}

impl Layout {
    pub fn read_page_breaks(&mut self, kind: u16, data: &[u8]) -> Result<usize> {
        let count = usize::from(word(data.get(..2).context("truncated page-break count")?));
        let horizontal = kind == 0x001b;
        let source_limit = if horizontal { 1026 } else { 255 };
        ensure!(
            count <= source_limit && data.len() == 2 + count * 6,
            "invalid BIFF page-break count or body"
        );
        let breaks = if horizontal {
            &mut self.horizontal_breaks
        } else {
            &mut self.vertical_breaks
        };
        let mut skipped = 0;
        for raw in data[2..].chunks_exact(6) {
            let [position, start, end] = [0, 2, 4].map(|offset| word(&raw[offset..]));
            let full_span = start == 0
                && if horizontal {
                    matches!(end, 255 | 16383)
                } else {
                    end == u16::MAX
                };
            if full_span && position != 0 && (horizontal || position < 256) {
                breaks.insert(u32::from(position));
            } else {
                skipped += 1;
            }
        }
        Ok(skipped)
    }

    pub fn repair_optional_layout(&mut self, mut report: impl FnMut(String)) {
        self.exact_row_heights = true;
        self.omit_default_page_setup = self
            .setup
            .as_ref()
            .is_none_or(|setup| setup.paper == 0 || setup.flags & 4 != 0);
        if self.frozen
            && !self
                .pane
                .is_some_and(|(x, y, _, left)| x < 256 && left < 256 && (x != 0 || y != 0))
        {
            self.frozen = false;
            self.pane = None;
            report("冻结窗格坐标无效或缺失，已保留普通视图".to_owned());
        }
        if let Some(setup) = &self.setup {
            if setup.flags & 4 == 0 && setup.paper > u16::from(u8::MAX) {
                report(format!(
                    "纸张代码 {} 无法迁移，使用默认纸张并保留其他打印设置",
                    setup.paper
                ));
            }
        }
    }

    pub fn read(
        &mut self,
        kind: u16,
        data: &[u8],
        notices: &mut BTreeSet<&'static str>,
        extended: bool,
    ) -> Result<()> {
        if extended {
            self.protection.read(kind, data)?;
        }
        match kind {
            0x0006 | 0x00fd | 0x0203 | 0x027e | 0x0204 | 0x0205 | 0x00d6 | 0x0201 => {
                ensure!(data.len() >= 6, "truncated styled cell");
                self.cell(
                    word(data),
                    word(&data[2..]),
                    word(&data[4..]),
                    kind == 0x0201,
                )?;
            }
            0x00bd | 0x00be => {
                let step = if kind == 0x00bd { 6 } else { 2 };
                ensure!(data.len() >= 6 + step, "truncated multiple cell record");
                let start = word(&data[2..]);
                let end = word(&data[data.len() - 2..]);
                ensure!(
                    start <= end
                        && end < 256
                        && data.len() == 6 + step * usize::from(end - start + 1),
                    "invalid multiple cell coordinates"
                );
                for (col, cell) in (start..=end).zip(data[4..data.len() - 2].chunks_exact(step)) {
                    self.cell(word(data), col, word(cell), kind == 0x00be)?;
                }
            }
            0x0208 => {
                ensure!(data.len() == 16, "invalid ROW length");
                let custom = (data[12] & 0x80 != 0).then(|| word(&data[14..]) & 0x0fff);
                self.rows.insert(
                    word(data),
                    (word(&data[6..]) & 0x7fff, data[12] & 0x20 != 0, custom),
                );
            }
            0x0225 => {
                ensure!(data.len() == 4, "invalid DefaultRowHeight length");
                self.default_height = Some(word(&data[2..]));
                self.hide_unused_rows = data[0] & 2 != 0;
            }
            0x007d => {
                ensure!(data.len() >= 10, "truncated COLINFO");
                let (first, last) = (word(data), word(&data[2..]));
                ensure!(first <= last && last <= 256, "invalid COLINFO range");
                for col in first..=last.min(255) {
                    self.columns
                        .insert(col, (data[8] & 1 != 0, word(&data[6..]) & 0x0fff));
                    self.widths.insert(col, word(&data[4..]));
                }
            }
            0x0099 | 0x0055 => {
                ensure!(data.len() >= 2, "truncated default column width");
                if kind == 0x0099 || self.default_width.is_none() {
                    let width = word(data);
                    // Excel 16.0 SaveAs omits DEFAULTCOLWIDTH=8 from XLSX and
                    // uses the workbook's standard width instead. Keeping an
                    // explicit width="8" changes the visible width under the
                    // source's default font and shifts drawing anchors.
                    self.default_width = if kind == 0x0055 && width == 8 {
                        None
                    } else {
                        Some(f64::from(width) / if kind == 0x0099 { 256.0 } else { 1.0 })
                    };
                }
            }
            0x023e => {
                ensure!(data.len() >= 2, "truncated WINDOW2");
                let flags = word(data);
                self.frozen = flags & 8 != 0;
                self.hide_zero_values = flags & 0x10 == 0;
                if extended {
                    self.selected_tabs.push(flags & 0x0200 != 0);
                }
            }
            0x0041 => {
                ensure!(data.len() == 10, "invalid PANE length");
                self.pane = Some((
                    word(data),
                    word(&data[2..]),
                    word(&data[4..]),
                    word(&data[6..]),
                ));
            }
            0x0081 => {
                ensure!(data.len() >= 2, "truncated WSBOOL");
                self.fit = word(if data.len() >= 4 { &data[2..] } else { data }) & 0x0100 != 0;
            }
            0x00a1 => {
                ensure!(data.len() >= 34, "truncated SETUP");
                self.setup = Some(Setup {
                    paper: word(data),
                    scale: word(&data[2..]),
                    first: word(&data[4..]),
                    width: word(&data[6..]),
                    height: word(&data[8..]),
                    flags: word(&data[10..]),
                    header: margin(&data[16..])?,
                    footer: margin(&data[24..])?,
                });
            }
            0x0026..=0x0029 => self.margins[usize::from(kind - 0x0026)] = Some(margin(data)?),
            0x0014 | 0x0015 => {
                let value = if data.is_empty() {
                    String::new()
                } else {
                    ensure!(data.len() >= 3, "truncated print header or footer");
                    unicode(&data[3..], usize::from(word(data)), data[2])?
                };
                ensure!(
                    value.encode_utf16().count() <= 255,
                    "UNSUPPORTED: print header/footer exceeds XLSX limit"
                );
                if value.contains("&G") || value.contains("&[Picture]") {
                    notices.insert("页眉页脚图片未迁移");
                }
                if kind == 0x0014 {
                    self.header = value;
                } else {
                    self.footer = value;
                }
            }
            0x0083 | 0x0084 | 0x002a | 0x002b => {
                ensure!(data.len() >= 2, "truncated print option");
                match kind {
                    0x0083 => self.horizontal_center = word(data) != 0,
                    0x0084 => self.vertical_center = word(data) != 0,
                    0x002a => self.headings = word(data) != 0,
                    _ => self.gridlines = word(data) != 0,
                }
            }
            0x005d | 0x00ec | 0x001c if !extended => {
                notices.insert("批注、图片、图表或其他绘图对象未迁移");
            }
            0x005d if !matches!(data.get(4..6), Some([2 | 3 | 5 | 8 | 25, 0])) => {
                notices.insert("图表、控件或其他绘图对象未迁移");
            }
            0x01b0 | 0x01b1 | 0x0879 | 0x087a if self.conditional_formats.is_empty() => {
                notices.insert("条件格式未迁移");
            }
            0x01b2 | 0x01be if !extended => {
                notices.insert("单元格数据验证规则未迁移");
            }
            0x01ba if extended => {
                let name = crate::vba::code_name(data)?;
                ensure!(
                    self.vba_name.replace(name).is_none(),
                    "duplicate worksheet CodeName"
                );
            }
            0x01b8 => {
                notices.insert("单元格超链接对象未迁移");
            }
            0x00b0 | 0x00b1 if !extended => {
                notices.insert("透视表结构未迁移");
            }
            0x009d if !extended => {
                notices.insert("自动筛选状态未迁移，保留已存单元格和行列隐藏状态");
            }
            0x001a | 0x001b => {
                if data.len() > 2 {
                    notices.insert("手工分页符未迁移");
                }
            }
            0x089c => {
                notices.insert("扩展页眉页脚未迁移，保留普通页眉页脚");
            }
            0x005e => anyhow::bail!("UNSUPPORTED: uncalculated BIFF formula has no reliable cache"),
            _ => {}
        }
        Ok(())
    }

    fn cell(&mut self, row: u16, col: u16, xf: u16, blank: bool) -> Result<()> {
        let pos = (u32::from(row), u32::from(col));
        ensure!(col < 256, "invalid BIFF8 cell column");
        self.cells.insert(pos, xf & 0x0fff);
        if blank {
            self.blanks.insert(pos);
        } else {
            self.blanks.remove(&pos);
        }
        Ok(())
    }

    pub fn picture_column_pixels(&self, column: u16) -> u32 {
        let stored_width = self
            .widths
            .get(&column)
            .copied()
            .map(u32::from)
            .or_else(|| {
                self.default_width
                    .map(|width| (width * 256.0).round() as u32)
            });
        // Excel's implicit standard column width in the paired SaveAs output
        // is 72 px. BIFF column widths use the workbook's default-font digit
        // width; the paired Excel 16.0 fixtures use 8 px plus the standard
        // rounding term for explicit widths.
        stored_width.map_or(72, |width| (width + 128 / 8) * 8 / 256)
    }

    pub(super) fn note_vml_anchor_coordinates(&self, anchor: [u16; 9]) -> Result<[u16; 8]> {
        let [_, left, start_dx, top, start_dy, right, end_dx, bottom, end_dy] = anchor;
        let column_offset = |column: u16, fraction: u16| -> Result<u16> {
            let pixels = if self.columns.get(&column).is_some_and(|entry| entry.0) {
                0
            } else {
                self.picture_column_pixels(column)
            };
            let offset = (u64::from(pixels) * u64::from(fraction) + 512) / 1024;
            u16::try_from(offset).context("note VML column offset exceeds its limit")
        };
        let row_offset = |row: u16, fraction: u16| -> Result<u16> {
            let height_twips = if self.rows.get(&row).is_some_and(|entry| entry.1) {
                0
            } else {
                self.picture_row_twips(row)
            };
            let pixels = (u32::from(height_twips) + 7) / 15;
            let offset = (u64::from(pixels) * u64::from(fraction) + 128) / 256;
            u16::try_from(offset).context("note VML row offset exceeds its limit")
        };
        Ok([
            left,
            column_offset(left, start_dx)?,
            top,
            row_offset(top, start_dy)?,
            right,
            column_offset(right, end_dx)?,
            bottom,
            row_offset(bottom, end_dy)?,
        ])
    }

    pub(super) fn chart_width_for_writer(&self, anchor: [u16; 9]) -> Result<u32> {
        let [_, left, start_dx, _, _, right, end_dx, _, _] = anchor;
        ensure!(left < right, "invalid BIFF chart columns");
        let hidden = |column| self.columns.get(&column).is_some_and(|entry| entry.0);
        ensure!(!hidden(left), "chart starts in a hidden column");
        let writer_columns: u64 = (left..right)
            .map(|column| {
                if hidden(column) {
                    0
                } else if self.widths.contains_key(&column) {
                    u64::from(self.picture_column_pixels(column))
                } else {
                    // rust_xlsxwriter 0.101 uses a fixed 64 px default for
                    // drawing geometry, while Excel's implicit standard
                    // width in the paired COM output is 72 px.
                    64
                }
            })
            .sum();
        let end_width = if hidden(right) {
            0
        } else {
            self.picture_column_pixels(right)
        };
        let start_offset =
            (u64::from(self.picture_column_pixels(left)) * u64::from(start_dx) + 512) / 1024;
        let end_offset = (u64::from(end_width) * u64::from(end_dx) + 512) / 1024;
        let width = writer_columns
            .checked_add(end_offset)
            .and_then(|end| end.checked_sub(start_offset))
            .context("invalid chart extent for rust_xlsxwriter geometry")?;
        ensure!(width > 0, "empty chart extent for rust_xlsxwriter geometry");
        u32::try_from(width).context("chart width exceeds writer limit")
    }

    pub fn picture_row_twips(&self, row: u16) -> u16 {
        self.rows
            .get(&row)
            .map_or_else(|| self.default_height.unwrap_or(300), |entry| entry.0)
    }

    pub fn picture_col_offset(&self, column: u16) -> u64 {
        (0..column)
            .filter(|index| !self.columns.get(index).is_some_and(|entry| entry.0))
            .map(|index| u64::from(self.picture_column_pixels(index)) * 9525)
            .sum()
    }

    pub fn picture_row_offset(&self, row: u16) -> u64 {
        let default = if self.hide_unused_rows {
            0
        } else {
            u64::from(self.default_height.unwrap_or(300))
        };
        let explicit = self.rows.range(..row);
        let unlisted = u64::from(row) - explicit.clone().count() as u64;
        let listed: u64 = explicit
            .filter(|(_, (_, hidden, _))| !hidden)
            .map(|(_, (height, _, _))| u64::from(*height))
            .sum();
        (unlisted * default + listed) * 635
    }

    pub fn used_formats(&self, out: &mut BTreeSet<u16>) {
        out.extend(self.cells.values().copied());
        out.extend(self.rows.values().filter_map(|(_, _, v)| *v));
        out.extend(self.columns.values().map(|(_, xf)| *xf));
    }

    pub fn apply(
        &self,
        sheet: &mut Worksheet,
        styles: &BTreeMap<u16, Format>,
        notices: &mut BTreeSet<&'static str>,
        extended: bool,
    ) -> Result<()> {
        if !self.horizontal_breaks.is_empty() {
            sheet.set_page_breaks(
                &self
                    .horizontal_breaks
                    .iter()
                    .copied()
                    .take(1023)
                    .collect::<Vec<_>>(),
            )?;
            if self.horizontal_breaks.len() > 1023 {
                notices.insert("手工行分页符超过写入上限，已保留前 1023 个");
            }
        }
        if !self.vertical_breaks.is_empty() {
            sheet.set_vertical_page_breaks(
                &self.vertical_breaks.iter().copied().collect::<Vec<_>>(),
            )?;
        }
        if let Some(height) = self.default_height {
            sheet.set_default_row_height(f64::from(height) / 20.0);
        }
        sheet.hide_unused_rows(self.hide_unused_rows);
        for (&row, &(height, hidden, format)) in &self.rows {
            let row = u32::from(row);
            if height != 0 {
                sheet.set_row_height(row, f64::from(height) / 20.0)?;
            }
            if hidden || height == 0 {
                sheet.set_row_hidden(row)?;
            }
            if let Some(xf) = format {
                sheet.set_row_format(row, &styles[&xf])?;
            }
        }
        for (&col, &(hidden, format)) in &self.columns {
            // Width is set here to emit column metadata, then corrected in XML
            // because the writer adds pixel padding to character widths.
            let width = self.widths[&col];
            sheet.set_column_width(col, f64::from(width) / 256.0)?;
            if hidden || width == 0 {
                sheet.set_column_hidden(col)?;
            }
            sheet.set_column_format(col, &styles[&format])?;
        }
        if self.frozen {
            let (x, y, top, left) = self
                .pane
                .context("frozen worksheet is missing its PANE record")?;
            sheet.set_freeze_panes(u32::from(y), x)?;
            sheet.set_freeze_panes_top_cell(u32::from(top), left)?;
        } else if self.pane.is_some() {
            notices.insert("非冻结式拆分窗格未迁移");
        }
        let [left, right, top, bottom] = self.margins;
        let (header, footer) = self
            .setup
            .as_ref()
            .map_or((0.3, 0.3), |p| (p.header, p.footer));
        sheet.set_margins(
            left.unwrap_or(0.75),
            right.unwrap_or(0.75),
            top.unwrap_or(1.0),
            bottom.unwrap_or(1.0),
            header,
            footer,
        );
        if let Some(p) = &self.setup {
            if p.paper != 0 && p.flags & 4 == 0 {
                match u8::try_from(p.paper) {
                    Ok(paper) => {
                        sheet.set_paper_size(paper);
                    }
                    Err(_) if extended => (),
                    Err(error) => return Err(error).context("unsupported print paper size"),
                }
                if p.flags & 0x40 == 0 {
                    if p.flags & 2 != 0 {
                        sheet.set_portrait();
                    } else {
                        sheet.set_landscape();
                    }
                }
                if self.fit {
                    sheet.set_print_fit_to_pages(p.width, p.height);
                } else if (10..=400).contains(&p.scale) {
                    sheet.set_print_scale(p.scale);
                } else {
                    notices.insert("无法解释的打印缩放设置未迁移");
                }
                if p.flags & 0x80 != 0 && p.first != 0 {
                    sheet.set_print_first_page_number(p.first);
                }
                if p.flags & 1 != 0 {
                    sheet.set_page_order(true);
                }
                sheet.set_print_black_and_white(p.flags & 8 != 0);
                sheet.set_print_draft(p.flags & 16 != 0);
            }
        }
        if self.horizontal_center {
            sheet.set_print_center_horizontally(true);
        }
        if self.vertical_center {
            sheet.set_print_center_vertically(true);
        }
        if self.gridlines {
            sheet.set_print_gridlines(true);
        }
        if self.headings {
            sheet.set_print_headings(true);
        }
        if !self.header.is_empty() {
            sheet.set_header(sectioned(&self.header));
        }
        if !self.footer.is_empty() {
            sheet.set_footer(sectioned(&self.footer));
        }
        Ok(())
    }
}

fn margin(data: &[u8]) -> Result<f64> {
    let bytes = data.get(..8).context("truncated print margin")?;
    let value = f64::from_le_bytes(bytes.try_into()?);
    ensure!(
        value.is_finite() && value >= 0.0,
        "invalid BIFF print margin"
    );
    Ok(value)
}

fn sectioned(text: &str) -> String {
    let mut chars = text.chars();
    while let Some(ch) = chars.next() {
        if ch == '&' && matches!(chars.next(), Some('L' | 'C' | 'R')) {
            return text.to_owned();
        }
    }
    format!("&C{text}")
}

#[cfg(test)]
mod tests {
    use super::*;
    use rust_xlsxwriter::Workbook;
    use std::io::{Cursor, Read};

    #[test]
    fn optional_view_and_paper_fallback_preserve_other_print_settings() -> Result<()> {
        let mut layout = Layout::default();
        let mut notices = BTreeSet::new();
        layout.read(0x023e, &[0x18, 0], &mut notices, true)?;
        let mut setup = [0; 34];
        setup[..2].copy_from_slice(&300_u16.to_le_bytes());
        setup[2..4].copy_from_slice(&80_u16.to_le_bytes());
        setup[16..24].copy_from_slice(&0.3_f64.to_le_bytes());
        setup[24..32].copy_from_slice(&0.3_f64.to_le_bytes());
        layout.read(0x00a1, &setup, &mut notices, true)?;

        let mut warnings = Vec::new();
        layout.repair_optional_layout(|message| warnings.push(message));
        assert_eq!(warnings.len(), 2);
        assert!(warnings[0].contains("冻结窗格"));
        assert!(warnings[1].contains("纸张代码 300"));
        let mut output = Workbook::new();
        let sheet = output.add_worksheet();
        layout.apply(sheet, &BTreeMap::new(), &mut notices, true)?;
        let mut archive = zip::ZipArchive::new(Cursor::new(output.save_to_buffer()?))?;
        let mut xml = String::new();
        archive
            .by_name("xl/worksheets/sheet1.xml")?
            .read_to_string(&mut xml)?;
        let xml = Document::parse(&xml)?;
        assert!(!xml
            .descendants()
            .any(|node| node.has_tag_name((SHEET_NS, "pane"))));
        let page = xml
            .descendants()
            .find(|node| node.has_tag_name((SHEET_NS, "pageSetup")))
            .context("missing print settings")?;
        assert_eq!(page.attribute("scale"), Some("80"));
        assert_eq!(page.attribute("orientation"), Some("landscape"));
        assert_ne!(page.attribute("paperSize"), Some("300"));
        Ok(())
    }

    #[test]
    fn excel_default_biff_column_width_is_implicit_but_nonstandard_is_kept() -> Result<()> {
        let mut layout = Layout::default();
        let mut notices = BTreeSet::new();
        layout.read(0x0055, &8_u16.to_le_bytes(), &mut notices, true)?;
        assert_eq!(layout.default_width, None);
        assert_eq!(layout.picture_column_pixels(0), 72);

        layout.read(0x0055, &9_u16.to_le_bytes(), &mut notices, true)?;
        assert_eq!(layout.default_width, Some(9.0));
        assert_eq!(layout.picture_column_pixels(0), 72);

        layout.widths.insert(1, 2_464_u16);
        assert_eq!(layout.picture_column_pixels(1), 77);
        Ok(())
    }

    #[test]
    fn biff_note_anchor_fractions_convert_to_vml_pixels() -> Result<()> {
        let mut layout = Layout::default();
        let mut notices = BTreeSet::new();
        layout.read(0x0055, &8_u16.to_le_bytes(), &mut notices, true)?;
        layout.read(0x0225, &[0, 0, 0x1d, 0x01], &mut notices, true)?;
        layout.widths.insert(1, 2_464);
        layout.rows.insert(2, (285, true, None));
        layout.rows.insert(4, (285, true, None));

        let anchor = [0, 6, 213, 0, 27, 7, 1010, 6, 67];
        assert_eq!(
            layout.note_vml_anchor_coordinates(anchor)?,
            [6, 15, 0, 2, 7, 71, 6, 5]
        );
        Ok(())
    }

    #[test]
    fn chart_writer_width_targets_excel_default_column_geometry() -> Result<()> {
        let mut layout = Layout::default();
        let mut notices = BTreeSet::new();
        layout.read(0x0055, &8_u16.to_le_bytes(), &mut notices, true)?;
        let anchor = [0, 6, 612, 1, 108, 13, 270, 20, 243];
        assert_eq!(layout.chart_width_for_writer(anchor)?, 424);

        layout.widths.insert(8, 9 * 256);
        assert_eq!(layout.chart_width_for_writer(anchor)?, 432);
        Ok(())
    }
}
