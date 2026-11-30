use crate::biff::word;
use crate::package::{escape_text, SHEET_NS};
use crate::style::StyleRecords;
use anyhow::{bail, ensure, Context, Result};
use roxmltree::Document;
use rust_xlsxwriter::utility::row_col_to_cell;
use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write;

const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const XM: &str = "http://schemas.microsoft.com/office/excel/2006/main";
const RULE_EXT: &str = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}";
const SHEET_EXT: &str = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";

#[derive(Default)]
pub struct ConditionalFormats {
    rules: String,
    bar_extensions: String,
    classic: Vec<ClassicGroup>,
}

struct ClassicGroup {
    range: String,
    rules: Vec<ClassicRule>,
}

struct ClassicRule {
    priority: usize,
    stop: bool,
    operator: Option<&'static str>,
    formulas: String,
    dxf: Option<String>,
}

impl ConditionalFormats {
    pub fn is_empty(&self) -> bool {
        self.rules.is_empty() && self.classic.is_empty()
    }

    pub fn dxfs(&self) -> impl Iterator<Item = &str> {
        self.classic
            .iter()
            .flat_map(|group| &group.rules)
            .filter_map(|rule| rule.dxf.as_deref())
    }

    pub fn read(
        records: &[(u16, &[u8])],
        sheet: usize,
        styles: &StyleRecords<'_>,
        mut report: impl FnMut(anyhow::Error),
    ) -> Self {
        let count = records.iter().filter(|(kind, _)| *kind == 0x087a).count();
        let mut priorities = BTreeSet::new();
        let classic = match read_classic(records, styles, count != 0, &mut priorities, &mut report)
        {
            Ok(groups) => groups,
            Err(error) => {
                priorities.clear();
                report(error.context("classic conditional formatting"));
                Vec::new()
            }
        };
        let has_classic = records
            .iter()
            .any(|&(kind, _)| matches!(kind, 0x01b0 | 0x01b1 | 0x087b));
        let mut output = Self {
            classic,
            ..Self::default()
        };
        let mut consumed = 0;
        let mut next = 0;
        while let Some(&(kind, data)) = records.get(next) {
            let ordinal = next;
            next += 1;
            if kind != 0x0879 {
                if kind == 0x087a {
                    consumed += 1;
                    report(anyhow::anyhow!(
                        "BIFF record {ordinal}: CF12 outside a CondFmt12 group"
                    ));
                }
                continue;
            }
            let start = next;
            while records.get(next).is_some_and(|&(kind, _)| kind == 0x087a) {
                next += 1;
            }
            let first_rule = consumed;
            consumed += next - start;
            let parsed = (|| -> Result<_> {
                let (range, rules) = group(data)?;
                ensure!(
                    usize::from(rules) == next - start,
                    "CondFmt12 group CF12 rule count mismatch"
                );
                let mut markup = format!(r#"<conditionalFormatting sqref="{range}">"#);
                let mut group_extensions = String::new();
                let mut group_priorities = BTreeSet::new();
                for (position, &(_, data)) in records[start..next].iter().enumerate() {
                    let index = first_rule + position;
                    ensure!(
                        !has_classic || data.get(27..29).is_some_and(|value| word(value) != 0),
                        "mixed classic and CF12 rules require explicit priorities"
                    );
                    let fallback = count + 1 - index;
                    let (priority, kind, rule_markup) = match data.get(12) {
                        Some(3) => {
                            let (priority, base) = color_scale(data, fallback, styles)?;
                            (priority, "colorScale", base)
                        }
                        Some(4) => {
                            let id = format!("{{A081FE01-0000-4000-8000-{sheet:04X}{index:08X}}}");
                            let (priority, base, extension) =
                                data_bar(data, fallback, &id, styles)?;
                            group_extensions.push_str(&extension);
                            (priority, "dataBar", base)
                        }
                        Some(6) => {
                            let (priority, base) = icon_set(data, fallback)?;
                            (priority, "iconSet", base)
                        }
                        Some(kind) => bail!("unsupported CF12 rule type {kind}"),
                        None => bail!("truncated CF12 rule type"),
                    };
                    ensure!(
                        !priorities.contains(&priority) && group_priorities.insert(priority),
                        "duplicate CF12 priority"
                    );
                    write!(
                        markup,
                        r#"<cfRule type="{kind}" priority="{priority}">{rule_markup}</cfRule>"#
                    )?;
                }
                markup.push_str("</conditionalFormatting>");
                if !group_extensions.is_empty() {
                    group_extensions = format!("<x14:conditionalFormatting>{group_extensions}<xm:sqref>{range}</xm:sqref></x14:conditionalFormatting>");
                }
                Ok((markup, group_extensions, group_priorities))
            })();
            match parsed {
                Ok((markup, extensions, group_priorities)) => {
                    output.rules.push_str(&markup);
                    output.bar_extensions.push_str(&extensions);
                    priorities.extend(group_priorities);
                }
                Err(error) => report(error.context(format!("CondFmt12 BIFF record {ordinal}"))),
            }
        }
        output
    }

    pub fn insert_xml(&self, xml: &mut String, mut dxf_id: usize) -> Result<()> {
        if self.is_empty() {
            return Ok(());
        }
        let doc = Document::parse(xml)?;
        let root = doc.root_element();
        ensure!(
            !root
                .children()
                .any(|node| node.has_tag_name((SHEET_NS, "conditionalFormatting"))),
            "duplicate worksheet conditional formatting"
        );
        let point = root
            .children()
            .find(|node| {
                node.tag_name().namespace() == Some(SHEET_NS)
                    && matches!(
                        node.tag_name().name(),
                        "dataValidations" | "hyperlinks" | "printOptions" | "pageMargins"
                    )
            })
            .context("missing worksheet conditional-format insertion point")?
            .range()
            .start;
        if !self.bar_extensions.is_empty() {
            let extension = format!(
                r#"<ext uri="{SHEET_EXT}"><x14:conditionalFormattings xmlns:x14="{X14}" xmlns:xm="{XM}">{}</x14:conditionalFormattings></ext>"#,
                self.bar_extensions
            );
            let mut lists = root
                .children()
                .filter(|node| node.has_tag_name((SHEET_NS, "extLst")));
            let (at, markup) = if let Some(list) = lists.next() {
                ensure!(
                    lists.next().is_none()
                        && !list
                            .children()
                            .any(|node| node.attribute("uri") == Some(SHEET_EXT)),
                    "duplicate worksheet data-bar extension"
                );
                let at = list.range().end;
                ensure!(
                    xml[..at].ends_with("</extLst>"),
                    "unexpected worksheet extension element"
                );
                (at - "</extLst>".len(), extension)
            } else {
                let end = root.range().end;
                ensure!(
                    xml[..end].ends_with("</worksheet>"),
                    "unexpected worksheet root element"
                );
                (
                    end - "</worksheet>".len(),
                    format!("<extLst>{extension}</extLst>"),
                )
            };
            xml.insert_str(at, &markup);
        }
        let mut markup = self.rules.clone();
        for group in &self.classic {
            write!(markup, r#"<conditionalFormatting sqref="{}">"#, group.range)?;
            for rule in &group.rules {
                let kind = if rule.operator.is_some() {
                    "cellIs"
                } else {
                    "expression"
                };
                write!(
                    markup,
                    r#"<cfRule type="{kind}" priority="{}" stopIfTrue="{}""#,
                    rule.priority,
                    u8::from(rule.stop)
                )?;
                if let Some(operator) = rule.operator {
                    write!(markup, r#" operator="{operator}""#)?;
                }
                if rule.dxf.is_some() {
                    write!(markup, r#" dxfId="{dxf_id}""#)?;
                    dxf_id += 1;
                }
                write!(markup, ">{}</cfRule>", rule.formulas)?;
            }
            markup.push_str("</conditionalFormatting>");
        }
        xml.insert_str(point, &markup);
        Ok(())
    }
}

fn area(data: &[u8]) -> Result<[u16; 4]> {
    let r = std::array::from_fn(|i| word(&data[i * 2..]));
    ensure!(
        r[0] <= r[1] && r[2] <= r[3] && r[3] < 256,
        "invalid conditional format range"
    );
    Ok(r)
}

fn group(data: &[u8]) -> Result<(String, u16)> {
    ensure!(
        data.len() >= 26 && data[..4] == [0x79, 8, 1, 0] && data[4..12] == data[16..24],
        "unsupported CondFmt12 range header"
    );
    let (range, rules, _) = group_ranges(&data[12..])?;
    Ok((range, rules))
}

fn group_ranges(data: &[u8]) -> Result<(String, u16, [u16; 4])> {
    ensure!(data.len() >= 14, "truncated BIFF conditional format group");
    let rules = word(data);
    let count = usize::from(word(&data[12..]));
    ensure!(
        count > 0 && rules > 0 && data.len() == 14 + count * 8 && word(&data[2..]) & 1 == 0,
        "invalid conditional format ranges or rule count"
    );
    let [top, bottom, left, right] = area(&data[4..12])?;
    let first = area(&data[14..22])?;
    let mut ranges = Vec::with_capacity(count);
    for data in data[14..].chunks_exact(8) {
        let [r0, r1, c0, c1] = area(data)?;
        ensure!(
            top <= r0 && r1 <= bottom && left <= c0 && c1 <= right,
            "conditional range outside group bounds"
        );
        let start = row_col_to_cell(u32::from(r0), c0);
        let end = row_col_to_cell(u32::from(r1), c1);
        ranges.push(if start == end {
            start
        } else {
            format!("{start}:{end}")
        });
    }
    Ok((ranges.join(" "), rules, first))
}

fn read_classic(
    records: &[(u16, &[u8])],
    styles: &StyleRecords<'_>,
    mixed: bool,
    priorities: &mut BTreeSet<usize>,
    report: &mut impl FnMut(anyhow::Error),
) -> Result<Vec<ClassicGroup>> {
    let mut groups = Vec::new();
    let mut extensions = BTreeMap::<u16, BTreeMap<u16, ClassicExtension<'_>>>::new();
    let mut unsafe_groups = BTreeSet::new();
    let mut group_id_counts = BTreeMap::<u16, usize>::new();
    for &(kind, raw) in records {
        match kind {
            0x01b0 => {
                if let Some(flags) = raw.get(2..4) {
                    *group_id_counts.entry(word(flags) >> 1).or_default() += 1;
                }
            }
            0x087b => match ClassicExtension::read(raw) {
                Ok(((id, index), entry)) => {
                    if extensions
                        .entry(id)
                        .or_default()
                        .insert(index, entry)
                        .is_some()
                    {
                        unsafe_groups.insert(id);
                        report(anyhow::anyhow!(
                            "CondFmt group ID {id}: duplicate CFEx rule binding"
                        ));
                    }
                }
                Err(error) => {
                    let Some(binding) = raw
                        .get(12..20)
                        .filter(|binding| binding[..4] == [0; 4] && raw.starts_with(&[0x7b, 0x08]))
                    else {
                        return Err(error).context("CFEx binding cannot be localized safely");
                    };
                    let id = word(&binding[4..]);
                    unsafe_groups.insert(id);
                    report(error.context(format!("CFEx for CondFmt group ID {id}")));
                }
            },
            _ => {}
        }
    }
    let mut ordinal = 0;
    let mut next = 0;
    while let Some(&(kind, raw)) = records.get(next) {
        let record = next;
        next += 1;
        if kind != 0x01b0 {
            if kind == 0x01b1 {
                ordinal += 1;
                report(anyhow::anyhow!(
                    "BIFF record {record}: CF outside a CondFmt group"
                ));
            }
            continue;
        }
        let start = next;
        while records.get(next).is_some_and(|&(kind, _)| kind == 0x01b1) {
            next += 1;
        }
        let first_priority = ordinal + 1;
        ordinal += next - start;
        let parsed = (|| -> Result<_> {
            let (range, count, first) = group_ranges(raw)?;
            let id = word(&raw[2..]) >> 1;
            ensure!(count <= 3, "classic CondFmt has more than three rules");
            ensure!(
                usize::from(count) == next - start,
                "CondFmt group is missing a CF rule or contains extra records"
            );
            ensure!(
                !unsafe_groups.contains(&id),
                "unsafe CFEx binding for CondFmt group ID {id}"
            );
            ensure!(
                !extensions.contains_key(&id) || group_id_counts.get(&id) == Some(&1),
                "ambiguous CondFmt group ID for CFEx"
            );
            let ext = extensions.remove(&id).unwrap_or_default();
            ensure!(
                ext.keys().all(|&index| index < count),
                "CFEx does not refer to an existing classic CF rule"
            );
            let mut rules = Vec::new();
            let mut group_priorities = BTreeSet::new();
            for (index, &(_, rule)) in records[start..next].iter().enumerate() {
                let ext = ext.get(&(index as u16));
                let mut rule_output = classic_rule(
                    rule,
                    (first[0], first[2]),
                    styles,
                    ext.and_then(|ext| ext.overlay),
                )?;
                if let Some(ext) = ext {
                    ensure!(
                        ext.range.is_none_or(|expected| expected == &raw[4..12]),
                        "CFEx range conflicts with CondFmt group"
                    );
                    ensure!(
                        (ext.comparison, ext.template) == (rule[1], rule[0] - 1),
                        "CFEx comparison or template conflicts with classic CF rule"
                    );
                    rule_output.priority = ext.priority;
                    rule_output.stop = ext.stop;
                } else {
                    ensure!(
                        !mixed,
                        "mixed classic and CF12 rules require explicit priorities"
                    );
                    rule_output.priority = first_priority + index;
                }
                ensure!(
                    !priorities.contains(&rule_output.priority)
                        && group_priorities.insert(rule_output.priority),
                    "duplicate conditional-format priority"
                );
                rules.push(rule_output);
            }
            Ok((ClassicGroup { range, rules }, group_priorities))
        })();
        match parsed {
            Ok((group, group_priorities)) => {
                priorities.extend(group_priorities);
                groups.push(group);
            }
            Err(error) => report(error.context(format!("CondFmt BIFF record {record}"))),
        }
    }
    for id in extensions
        .keys()
        .filter(|id| !group_id_counts.contains_key(*id))
    {
        report(anyhow::anyhow!(
            "CondFmt group ID {id}: CFEx does not refer to an existing classic CF rule"
        ));
    }
    Ok(groups)
}

struct ClassicExtension<'a> {
    range: Option<&'a [u8]>,
    overlay: Option<&'a [u8]>,
    priority: usize,
    stop: bool,
    comparison: u8,
    template: u8,
}

impl<'a> ClassicExtension<'a> {
    fn read(raw: &'a [u8]) -> Result<((u16, u16), Self)> {
        ensure!(
            raw.len() >= 43 && word(raw) == 0x087b && raw[12..16] == [0; 4],
            "unsupported CFEx header or rule type"
        );
        let range = match word(&raw[2..]) {
            0 if raw[4..12] == [0; 8] => None,
            1 => Some(&raw[4..12]),
            _ => bail!("invalid CFEx range header"),
        };
        let template = raw.len() - 17;
        ensure!(
            raw[template] == 16 && raw[template + 1..] == [0; 16],
            "unsupported CFEx template parameters"
        );
        let overlay = match raw[25] {
            0 if template == 26 => None,
            1 if template >= 30 => {
                let size = u32::from_le_bytes(raw[26..30].try_into()?) as usize;
                ensure!(
                    size == template - 30,
                    "CFEx differential overlay length mismatch"
                );
                Some(&raw[30..template])
            }
            _ => bail!("invalid CFEx differential overlay flag or length"),
        };
        ensure!(
            raw[24] & 1 != 0 && raw[24] & !0x0b == 0,
            "unsupported inactive CFEx rule or flags"
        );
        let priority = usize::from(word(&raw[22..]));
        ensure!(priority > 0, "CFEx requires an explicit nonzero priority");
        Ok((
            (word(&raw[16..]), word(&raw[18..])),
            Self {
                range,
                overlay,
                priority,
                stop: raw[24] & 2 != 0,
                comparison: raw[20],
                template: raw[21],
            },
        ))
    }
}

fn classic_rule(
    raw: &[u8],
    origin: (u16, u16),
    styles: &StyleRecords<'_>,
    overlay: Option<&[u8]>,
) -> Result<ClassicRule> {
    ensure!(raw.len() >= 12, "truncated classic CF rule");
    let first = usize::from(word(&raw[2..]));
    let second = usize::from(word(&raw[4..]));
    let at = raw
        .len()
        .checked_sub(first + second)
        .context("truncated classic CF formula")?;
    let comparison = raw[0] == 1 && (1..=8).contains(&raw[1]);
    let expression = raw[..2] == [2, 0];
    ensure!(
        (comparison || expression)
            && at >= 12
            && first > 0
            && (second > 0) == (comparison && matches!(raw[1], 1 | 2)),
        "invalid classic CF rule type or formula length"
    );
    let (mut style, remainder) = classic_format(&raw[6..at], styles)?;
    ensure!(
        remainder.is_empty(),
        "invalid classic CF differential style length"
    );
    if let Some(overlay) = overlay {
        let (mut extension, properties) = classic_format(overlay, styles)?;
        extension.read_color_overrides(properties)?;
        style.merge(extension);
    }
    let dxf = style.xml()?;
    let mut formulas = String::new();
    for bytes in [&raw[at..at + first], &raw[at + first..]]
        .into_iter()
        .filter(|bytes| !bytes.is_empty())
    {
        let formula = crate::validation::classic_conditional_formula(bytes, origin)?;
        write!(formulas, "<formula>{}</formula>", escape_text(&formula)?)?;
    }
    let operators = [
        "between",
        "notBetween",
        "equal",
        "notEqual",
        "greaterThan",
        "lessThan",
        "greaterThanOrEqual",
        "lessThanOrEqual",
    ];
    let operator = comparison.then(|| operators[usize::from(raw[1] - 1)]);
    Ok(ClassicRule {
        priority: 0,
        stop: true,
        operator,
        formulas,
        dxf,
    })
}

#[derive(Default)]
struct ClassicStyle {
    font: Option<ClassicFont>,
    fill: Option<u32>,
    borders: [Option<String>; 4],
}

#[derive(Default)]
struct ClassicFont {
    bold: Option<u8>,
    italic: Option<u8>,
    color: Option<String>,
}

impl ClassicStyle {
    fn read_color_overrides(&mut self, mut raw: &[u8]) -> Result<()> {
        if raw.is_empty() {
            return Ok(());
        }
        let header = take(&mut raw, 8)?;
        ensure!(
            header[..6] == [0, 0, 255, 255, 0, 0],
            "unsupported CFEx color extension header"
        );
        let mut seen = BTreeSet::new();
        for _ in 0..word(&header[6..]) {
            let prop = take(&mut raw, 20)?;
            let kind = word(prop);
            ensure!(
                word(&prop[2..]) == 20
                    && prop[4..8] == [2, 0, 0, 0]
                    && prop[11] == 255
                    && prop[12..] == [0; 8],
                "unsupported CFEx color extension property"
            );
            ensure!(seen.insert(kind), "duplicate CFEx color extension property");
            let rgb = u32::from_be_bytes([0, prop[8], prop[9], prop[10]]);
            match kind {
                4 if self.fill.is_some() => self.fill = Some(rgb),
                13 => {
                    self.font
                        .as_mut()
                        .context("CFEx extended color without a font record")?
                        .color = Some(format!(r#"rgb="FF{rgb:06X}""#))
                }
                _ => bail!("unsupported CFEx color extension target"),
            }
        }
        ensure!(raw.is_empty(), "trailing CFEx color extension data");
        Ok(())
    }

    fn merge(&mut self, overlay: Self) {
        if let Some(overlay_font) = overlay.font {
            let font = self.font.get_or_insert_with(ClassicFont::default);
            font.bold = overlay_font.bold.or(font.bold);
            font.italic = overlay_font.italic.or(font.italic);
            if overlay_font.color.is_some() {
                font.color = overlay_font.color;
            }
        }
        self.fill = overlay.fill.or(self.fill);
        for (side, override_side) in self.borders.iter_mut().zip(overlay.borders) {
            if override_side.is_some() {
                *side = override_side;
            }
        }
    }

    fn xml(&self) -> Result<Option<String>> {
        let mut markup = String::new();
        if let Some(font) = &self.font {
            if font.bold.is_some() || font.italic.is_some() || font.color.is_some() {
                markup.push_str("<font>");
                if let Some(bold) = font.bold {
                    write!(markup, r#"<b val="{bold}"/>"#)?;
                }
                if let Some(italic) = font.italic {
                    write!(markup, r#"<i val="{italic}"/>"#)?;
                }
                if let Some(color) = &font.color {
                    write!(markup, "<color {color}/>")?;
                }
                markup.push_str("</font>");
            }
        }
        if let Some(rgb) = self.fill {
            write!(
                markup,
                r#"<fill><patternFill patternType="solid"><fgColor rgb="FF{rgb:06X}"/></patternFill></fill>"#
            )?;
        }
        if self.borders.iter().any(Option::is_some) {
            markup.push_str("<border>");
            for side in self.borders.iter().flatten() {
                markup.push_str(side);
            }
            markup.push_str("</border>");
        }
        Ok((!markup.is_empty()).then(|| format!("<dxf>{markup}</dxf>")))
    }
}

fn classic_format<'a>(
    raw: &'a [u8],
    styles: &StyleRecords<'_>,
) -> Result<(ClassicStyle, &'a [u8])> {
    ensure!(
        raw.len() >= 6 && word(&raw[4..]) == 0,
        "invalid classic CF differential header"
    );
    let flags = u32::from_le_bytes(raw[..4].try_into()?);
    const BORDER: u32 = 0x1000_0000;
    const IGNORE_SIDES: u32 = 0x0000_3c00;
    let has_border = flags & BORDER != 0;
    let base_flags = if has_border {
        (flags & !BORDER) | IGNORE_SIDES
    } else {
        flags
    };
    let (font, fill, base_size) = match base_flags {
        0 => (false, false, 6),
        0x003f_ffff if has_border => (false, false, 6),
        0x203c_ffff => (false, true, 10),
        0x043f_ffff => (true, false, 124),
        0x243c_ffff => (true, true, 128),
        _ => bail!("unsupported classic CF differential style"),
    };
    let size = base_size + if has_border { 8 } else { 0 };
    let (raw, rest) = raw
        .split_at_checked(size)
        .context("invalid classic CF differential style length")?;
    let mut format = ClassicStyle::default();
    if font {
        format.font = Some(classic_font(&raw[6..124], styles)?);
    }
    if fill {
        let pattern = &raw[size - 4..];
        let colors = word(&pattern[2..]);
        ensure!(
            word(pattern) >> 10 == 1 && colors >> 7 == 65,
            "unsupported classic CF fill"
        );
        format.fill = Some(
            styles
                .indexed_rgb(u32::from(colors & 127))
                .context("invalid classic CF fill color")?,
        );
    }
    if has_border {
        let at = if font { 124 } else { 6 };
        classic_border(&raw[at..at + 8], flags, styles, &mut format.borders)?;
    }
    Ok((format, rest))
}

fn classic_font(raw: &[u8], styles: &StyleRecords<'_>) -> Result<ClassicFont> {
    let dword = |at| u32::from_le_bytes([raw[at], raw[at + 1], raw[at + 2], raw[at + 3]]);
    ensure!(
        raw[0] == 0
            && dword(64) == u32::MAX
            && word(&raw[74..]) == 0xffff
            && raw[76] == 0xff
            && dword(84) == 0
            && dword(92) == 1
            && dword(96) == 1
            && dword(68) & !2 == 0,
        "unsupported classic CF font fields"
    );
    let bold = match (dword(100), word(&raw[72..])) {
        (0, 700) => Some(1),
        (0, 400) => Some(0),
        (1, _) => None,
        _ => bail!("unsupported explicit classic CF font weight"),
    };
    let italic = match (dword(88), dword(68) & 2) {
        (0x98, bits) => Some(u8::from(bits != 0)),
        (0x9a, _) => None,
        _ => bail!("unsupported explicit classic CF font italic override"),
    };
    let color = match dword(80) {
        u32::MAX => None,
        0x7fff => Some(r#"auto="1""#.to_owned()),
        index => Some(format!(
            r#"rgb="FF{:06X}""#,
            styles
                .indexed_rgb(index)
                .context("unsupported classic CF font color")?
        )),
    };
    Ok(ClassicFont {
        bold,
        italic,
        color,
    })
}

fn classic_border(
    raw: &[u8],
    flags: u32,
    styles: &StyleRecords<'_>,
    borders: &mut [Option<String>; 4],
) -> Result<()> {
    const LINES: [&str; 14] = [
        "none",
        "thin",
        "medium",
        "dashed",
        "dotted",
        "thick",
        "double",
        "hair",
        "mediumDashed",
        "dashDot",
        "mediumDashDot",
        "dashDotDot",
        "mediumDashDotDot",
        "slantDashDot",
    ];
    let bits = u32::from_le_bytes(raw[..4].try_into()?);
    let colors = u32::from_le_bytes(raw[4..].try_into()?);
    for (index, (edge, color)) in [
        ("left", bits >> 16),
        ("right", bits >> 23),
        ("top", colors),
        ("bottom", colors >> 7),
    ]
    .into_iter()
    .enumerate()
    {
        if flags & (1 << (10 + index)) != 0 {
            continue;
        }
        let style = LINES
            .get((bits >> (4 * index) & 15) as usize)
            .context("unsupported classic CF border line")?;
        borders[index] = Some(if *style == "none" {
            format!(r#"<{edge} style="none"/>"#)
        } else {
            let rgb = styles
                .indexed_rgb(color & 127)
                .context("unsupported classic CF border color")?;
            format!(r#"<{edge} style="{style}"><color rgb="FF{rgb:06X}"/></{edge}>"#)
        });
    }
    Ok(())
}

fn take<'a>(data: &mut &'a [u8], length: usize) -> Result<&'a [u8]> {
    let (read, rest) = data
        .split_at_checked(length)
        .context("truncated CF12 payload")?;
    *data = rest;
    Ok(read)
}

fn number(data: &mut &[u8]) -> Result<f64> {
    let value = f64::from_le_bytes(take(data, 8)?.try_into()?);
    ensure!(value.is_finite(), "nonfinite CFGradient number");
    Ok(value)
}

fn read_header(data: &mut &[u8], kind: u8, template: u8, fallback: usize) -> Result<usize> {
    let header = take(data, 48)?;
    ensure!(
        header[..2] == [0x7a, 8]
            && header[2..12] == [0; 10]
            && header[12] == kind
            && header[13..27] == [0; 14]
            && header[29..32] == [template, 0, 16]
            && header[32..48] == [0; 16],
        "unsupported CF12 rule header"
    );
    let priority = usize::from(word(&header[27..]));
    Ok(if priority == 0 { fallback } else { priority })
}

fn threshold(
    data: &mut &[u8],
    allow_min: bool,
    allow_max: bool,
) -> Result<(&'static str, Option<String>)> {
    let header = take(data, 3)?;
    let size = usize::from(word(&header[1..]));
    if header[0] == 7 {
        ensure!(size > 0, "empty CF12 formula threshold");
        let formula = crate::validation::absolute_threshold_formula(take(data, size)?)?;
        let xml = escape_text(&formula)?
            .replace('\n', "&#10;")
            .replace('\t', "&#9;");
        return Ok(("formula", Some(xml)));
    }
    ensure!(
        size == 0,
        "unsupported formula parameter for this CF12 threshold type"
    );
    Ok(match header[0] {
        1 => ("num", Some(number(data)?.to_string())),
        2 if allow_min => ("min", None),
        3 if allow_max => ("max", None),
        4 | 5 => {
            let value = number(data)?;
            ensure!((0.0..=100.0).contains(&value), "invalid CF12 percentage");
            (
                if header[0] == 4 {
                    "percent"
                } else {
                    "percentile"
                },
                Some(value.to_string()),
            )
        }
        _ => bail!("unsupported CF12 threshold kind"),
    })
}

pub(super) fn color_attributes(data: &mut &[u8], styles: &StyleRecords<'_>) -> Result<String> {
    let color = take(data, 8)?;
    let rgb = match u32::from_le_bytes(color[..4].try_into()?) {
        1 => styles
            .indexed_rgb(u32::from_le_bytes(color[4..8].try_into()?))
            .context("unsupported CF12 color index outside the BIFF palette")?,
        2 => u32::from_be_bytes([0, color[4], color[5], color[6]]),
        3 => styles
            .theme
            .rgb(u32::from_le_bytes(color[4..8].try_into()?))?,
        _ => bail!("unsupported CF12 color type"),
    };
    let tint = number(data)?;
    ensure!((-1.0..=1.0).contains(&tint), "invalid CF12 color tint");
    Ok(format!(r#"rgb="FF{rgb:06X}" tint="{tint}""#))
}

fn color_scale(
    mut data: &[u8],
    zero_priority: usize,
    styles: &StyleRecords<'_>,
) -> Result<(usize, String)> {
    let priority = read_header(&mut data, 3, 2, zero_priority)?;
    let curve = take(&mut data, 6)?;
    let positions: &[f64] = match curve[2..] {
        [0, 2, 2, 2 | 3] => &[0.0, 1.0],
        [0, 3, 3, 2 | 3] => &[0.0, 0.5, 1.0],
        _ => bail!("unsupported CFGradient control points"),
    };
    let mut xml = String::from("<colorScale>");
    for (index, &position) in positions.iter().enumerate() {
        let (kind, value) = threshold(&mut data, index == 0, index + 1 == positions.len())?;
        ensure!(
            number(&mut data)? == position,
            "unsupported CFGradient domain"
        );
        write!(
            xml,
            r#"<cfvo type="{kind}" val="{}"/>"#,
            value.as_deref().unwrap_or("0").replace('"', "&quot;")
        )?;
    }
    for &position in positions {
        ensure!(
            number(&mut data)? == position,
            "unsupported CFGradient range"
        );
        write!(xml, "<color {}/>", color_attributes(&mut data, styles)?)?;
    }
    ensure!(data.is_empty(), "unexpected CFGradient trailing bytes");
    xml.push_str("</colorScale>");
    Ok((priority, xml))
}

fn data_bar(
    mut data: &[u8],
    zero_priority: usize,
    id: &str,
    styles: &StyleRecords<'_>,
) -> Result<(usize, String, String)> {
    let priority = read_header(&mut data, 4, 3, zero_priority)?;
    let flags = take(&mut data, 6)?;
    let (min, max) = (flags[4], flags[5]);
    ensure!(
        flags[2] == 0 && flags[3] & !3 == 0 && min < max && max <= 100,
        "invalid CFDatabar flags or lengths"
    );
    let show = u8::from(flags[3] & 2 == 0);
    let direction = if flags[3] & 1 == 0 {
        "leftToRight"
    } else {
        "rightToLeft"
    };
    let color = color_attributes(&mut data, styles)?;
    let low = threshold(&mut data, true, false)?;
    let high = threshold(&mut data, false, true)?;
    ensure!(data.is_empty(), "unexpected CFDatabar trailing bytes");
    let attrs = format!(r#"minLength="{min}" maxLength="{max}" showValue="{show}""#);
    let mut base = format!("<dataBar {attrs}>");
    let mut extension = format!(
        r#"<x14:cfRule type="dataBar" id="{id}"><x14:dataBar {attrs} direction="{direction}" negativeBarColorSameAsPositive="1" axisPosition="none">"#
    );
    for (kind, value) in [low, high] {
        if let Some(value) = value {
            write!(
                base,
                r#"<cfvo type="{kind}" val="{}"/>"#,
                value.replace('"', "&quot;")
            )?;
            write!(
                extension,
                r#"<x14:cfvo type="{kind}"><xm:f>{value}</xm:f></x14:cfvo>"#
            )?;
        } else {
            write!(base, r#"<cfvo type="{kind}"/>"#)?;
            write!(extension, r#"<x14:cfvo type="{kind}"/>"#)?;
        }
    }
    write!(
        base,
        r#"<color {color}/></dataBar><extLst><ext uri="{RULE_EXT}"><x14:id xmlns:x14="{X14}">{id}</x14:id></ext></extLst>"#
    )?;
    extension.push_str("</x14:dataBar></x14:cfRule>");
    Ok((priority, base, extension))
}

fn icon_set(mut data: &[u8], zero_priority: usize) -> Result<(usize, String)> {
    // Table order is the BIFF iIconSet value, not an SDK enum ordinal.
    const FAMILIES: [(&str, usize); 17] = [
        ("3Arrows", 3),
        ("3ArrowsGray", 3),
        ("3Flags", 3),
        ("3TrafficLights1", 3),
        ("3TrafficLights2", 3),
        ("3Signs", 3),
        ("3Symbols", 3),
        ("3Symbols2", 3),
        ("4Arrows", 4),
        ("4ArrowsGray", 4),
        ("4RedToBlack", 4),
        ("4Rating", 4),
        ("4TrafficLights", 4),
        ("5Arrows", 5),
        ("5ArrowsGray", 5),
        ("5Rating", 5),
        ("5Quarters", 5),
    ];
    let priority = read_header(&mut data, 6, 4, zero_priority)?;
    let [_, _, reserved, count, family, flags] = <[u8; 6]>::try_from(take(&mut data, 6)?)?;
    let &(family, expected) = FAMILIES
        .get(usize::from(family))
        .context("unsupported BIFF icon family")?;
    ensure!(
        reserved == 0 && flags & !5 == 0,
        "invalid CFMultistate flags"
    );
    ensure!(
        usize::from(count) == expected,
        "invalid CFMultistate state count"
    );
    let show = u8::from(flags & 1 == 0);
    let reverse = u8::from(flags & 4 != 0);
    let mut xml = format!(r#"<iconSet iconSet="{family}" showValue="{show}" reverse="{reverse}">"#);
    for index in 0..expected {
        let (kind, value) = threshold(&mut data, index == 0, index + 1 == expected)?;
        let gte = take(&mut data, 5)?[0];
        ensure!(gte <= 1, "invalid CFMStateItem equality flag");
        write!(
            xml,
            r#"<cfvo type="{kind}" val="{}" gte="{gte}"/>"#,
            value.as_deref().unwrap_or("0").replace('"', "&quot;")
        )?;
    }
    ensure!(data.is_empty(), "unexpected CFMultistate trailing bytes");
    xml.push_str("</iconSet>");
    Ok((priority, xml))
}
