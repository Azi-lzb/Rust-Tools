//! Import qualified BIFF8 worksheet conditional rules.
use super::{conditional_dxf as dxf, conditional_dxf::word};
use crate::{
    biff_records::WorkbookStyles,
    element_inner, element_prefix, escape_attr, escape_text, insert_child_ordered, part_text,
    replace_node, sheet_order,
    xls_3d_formula::{self, Links},
    CellCoord, XlsxEditor, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use std::collections::hash_map::RandomState;
use std::collections::{BTreeMap, BTreeSet};

#[path = "xls_conditional_cf12.rs"]
mod cf12;
#[path = "xls_conditional_colorscale.rs"]
mod colorscale;
#[path = "xls_conditional_databar.rs"]
mod databar;
#[path = "xls_conditional_iconset.rs"]
mod iconset;
use colorscale::ColorScale;
use databar::DataBar;
use iconset::IconSet;

const GROUP: u16 = 0x01b0;
const RULE: u16 = 0x01b1;
const GROUP12: u16 = 0x0879;
const RULE12: u16 = 0x087a;
const EXTENSION: u16 = 0x087b;
const LEGACY_CFEX_HEADER: [u8; 12] = [0x7b, 8, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
const OPERATORS: [&str; 8] = [
    "between",
    "notBetween",
    "equal",
    "notEqual",
    "greaterThan",
    "lessThan",
    "greaterThanOrEqual",
    "lessThanOrEqual",
];

enum RuleBody {
    Classic {
        operator: Option<&'static str>,
        formulas: Vec<String>,
        stop: bool,
    },
    ColorScale(ColorScale),
    DataBar(DataBar),
    IconSet(IconSet),
}

struct Rule {
    priority: usize,
    body: RuleBody,
    dxf: String,
}

struct Group {
    ranges: String,
    rules: Vec<Rule>,
}

#[derive(Default)]
pub(crate) struct Conditionals {
    sheets: Vec<(String, Vec<Group>)>,
    source_rules: usize,
    gaps: usize,
}

fn area(raw: &[u8]) -> Result<[u16; 4]> {
    let [a, b, c, d] = [word(raw, 0), word(raw, 2), word(raw, 4), word(raw, 6)];
    ensure!(
        a <= b && c <= d && d < 256,
        "invalid conditional range bounds"
    );
    Ok([a, b, c, d])
}

fn cfex_header_supported(header: &[u8]) -> bool {
    // The extension binds by group and rule index. An explicit FRT range
    // does not replace the ranges already read from CondFmt.
    header == LEGACY_CFEX_HEADER
        || header
            .strip_prefix(&[0x7b, 8, 1, 0])
            .is_some_and(|range| range.len() == 8 && area(range).is_ok())
}

#[cfg(test)]
#[test]
fn cfex_accepts_measured_headers_and_rejects_invalid_ranges() {
    let mut explicit = [0x7b, 8, 1, 0, 0, 0, 9, 0, 1, 0, 1, 0];
    assert!(cfex_header_supported(&LEGACY_CFEX_HEADER));
    assert!(cfex_header_supported(&explicit));
    explicit[10] = 2;
    assert!(cfex_header_supported(&explicit));
    assert!(!cfex_header_supported(&explicit[..11]));
    explicit[2] = 0;
    assert!(!cfex_header_supported(&explicit));
    explicit[2] = 3;
    assert!(!cfex_header_supported(&explicit));
    explicit[2] = 1;
    explicit[8] = 3;
    assert!(!cfex_header_supported(&explicit));
}

fn header(raw: &[u8], legacy: bool) -> Result<Vec<[u16; 4]>> {
    ensure!(raw.len() >= 14, "short CondFmt");
    let count = usize::from(word(raw, 12));
    ensure!(
        count > 0 && raw.len() == 14 + count * 8 && (legacy || word(raw, 2) & 1 == 0),
        "invalid CondFmt ranges"
    );
    let bound = area(&raw[4..12])?;
    let ranges = raw[14..]
        .chunks_exact(8)
        .map(area)
        .collect::<Result<Vec<_>>>()?;
    ensure!(
        ranges
            .iter()
            .all(|r| r[0] >= bound[0] && r[1] <= bound[1] && r[2] >= bound[2] && r[3] <= bound[3]),
        "conditional range outside group bounds"
    );
    Ok(ranges)
}

fn advanced_header(raw: &[u8]) -> Result<&[u8]> {
    ensure!(
        raw.len() >= 26 && raw[..4] == [0x79, 8, 1, 0] && raw[4..12] == raw[16..24],
        "unmeasured CondFmt12 range header"
    );
    Ok(&raw[12..])
}

fn group_records(
    frames: &[(u16, usize, usize)],
    position: usize,
    count: usize,
    kind: u16,
) -> Result<&[(u16, usize, usize)]> {
    let (_, at, len) = frames[position];
    let following = frames
        .get(position + 1..position + 1 + count)
        .filter(|records| {
            !records.is_empty()
                && (kind == RULE12 || records.len() <= 3)
                && records.iter().all(|record| record.0 == kind)
        })
        .context("invalid conditional group rule count/sequence")?;
    ensure!(
        following[0].1 == at + 4 + len
            && following
                .windows(2)
                .all(|pair| pair[1].1 == pair[0].1 + 4 + pair[0].2),
        "noncontiguous conditional group rule records"
    );
    Ok(following)
}

fn direct_priorities(
    stream: &[u8],
    frames: &[(u16, usize, usize)],
) -> Option<BTreeMap<usize, usize>> {
    let mut offsets = Vec::new();
    for (index, &(kind, at, len)) in frames.iter().enumerate() {
        if kind != GROUP12 {
            continue;
        }
        let main = advanced_header(&stream[at + 4..at + 4 + len]).ok()?;
        header(main, false).ok()?;
        let following = group_records(frames, index, usize::from(word(main, 0)), RULE12).ok()?;
        for &(_, offset, size) in following {
            let format = stream[offset + 4..offset + 4 + size].get(12);
            if !matches!(format, Some(3 | 4 | 6)) {
                return None;
            }
            offsets.push(offset);
        }
    }
    let count = offsets.len();
    // Physical direct rules count backwards. CFEx-linked and classic rules are separate.
    Some(
        offsets
            .into_iter()
            .enumerate()
            .map(|(index, offset)| (offset, count + 1 - index))
            .collect(),
    )
}

fn coordinate(row: u16, column: u16) -> String {
    format!(
        "{}{}",
        CellCoord::column_name(u32::from(column) + 1),
        u32::from(row) + 1
    )
}

fn format_area([top, bottom, left, right]: [u16; 4]) -> String {
    let first = coordinate(top, left);
    if top == bottom && left == right {
        first
    } else {
        format!("{first}:{}", coordinate(bottom, right))
    }
}

fn rule(
    raw: &[u8],
    ext: Option<&[u8]>,
    position: usize,
    total: usize,
    has_cf12: bool,
    origin: (u16, u16),
    styles: &WorkbookStyles,
    links: Option<&Links>,
) -> Result<Rule> {
    ensure!(raw.len() >= 12, "short CF");
    let operator = match (raw[0], raw[1]) {
        (1, op @ 1..=8) => Some(OPERATORS[usize::from(op - 1)]),
        (2, 0) => None,
        (ct, cp) => anyhow::bail!("unmeasured CF type={ct} operator={cp}"),
    };
    let first = usize::from(word(raw, 2));
    let second = usize::from(word(raw, 4));
    let formulas_at = raw
        .len()
        .checked_sub(first + second)
        .context("truncated CF expressions")?;
    ensure!(
        first > 0 && formulas_at >= 12 && (raw[0] == 1 && matches!(raw[1], 1 | 2)) == (second > 0),
        "invalid conditional formula lengths"
    );
    let slice_end = formulas_at + first;
    let formulas = [&raw[formulas_at..slice_end], &raw[slice_end..]]
        .into_iter()
        .filter(|bits| !bits.is_empty())
        .map(|bits| crate::xls_validation_formula::render_classic_conditional(bits, origin, links))
        .collect::<Result<Vec<_>>>()?;
    let mut priority = position + 1;
    let mut stop = true;
    let dxfn = &raw[6..formulas_at];
    let mut overlay = None;
    if let Some(ex) = ext {
        ensure!(
            ex.len() >= 43
                && cfex_header_supported(&ex[..12])
                && ex[20] == raw[1]
                && ex[21] == if raw[0] == 1 { 0 } else { 1 }
                && ex[24] & !3 == 0
                && ex[25] <= 1,
            "unmeasured CFEx flags, comparison or template"
        );
        let limit = ex.len() - 17;
        ensure!(
            ex[limit] == 16 && ex[limit + 1..] == [0; 16],
            "unmeasured CFEx template data"
        );
        let declared = usize::from(word(ex, 22));
        priority = if declared != 0 {
            declared
        } else {
            // The three-placement counterfactual only qualified this all-classic cohort.
            ensure!(
                !has_cf12 && total == 3,
                "CFEx zero priority outside the measured three-rule context"
            );
            total + 1 - position
        };
        stop = ex[24] & 2 != 0;
        if ex[25] == 1 {
            ensure!(limit >= 30, "short CFEx DXFN12 size");
            let n = u32::from_le_bytes(ex[26..30].try_into()?) as usize;
            ensure!(n == limit - 30, "CFEx DXFN12 size mismatch");
            let extended = &ex[30..limit];
            let split = dxf::extended_size(extended)?;
            overlay = Some(extended.split_at(split));
        } else {
            ensure!(limit == 26, "unexpected CFEx style payload");
        }
    }
    Ok(Rule {
        priority,
        body: RuleBody::Classic {
            operator,
            formulas,
            stop,
        },
        dxf: dxf::render(dxfn, overlay, styles)?,
    })
}

impl Rule {
    fn append_xml(
        &self,
        xml: &mut String,
        prefix: &str,
        id: usize,
        link: Option<&str>,
    ) -> Result<()> {
        let kind = match &self.body {
            RuleBody::Classic {
                operator: Some(_), ..
            } => "cellIs",
            RuleBody::Classic { .. } => "expression",
            RuleBody::ColorScale(_) => "colorScale",
            RuleBody::DataBar(_) => "dataBar",
            RuleBody::IconSet(_) => "iconSet",
        };
        xml.push_str(&format!(
            "<{prefix}cfRule type=\"{kind}\" priority=\"{}\" dxfId=\"{id}\"",
            self.priority
        ));
        match &self.body {
            RuleBody::Classic {
                operator,
                formulas,
                stop,
            } => {
                if let Some(op) = operator {
                    xml.push_str(&format!(" operator=\"{op}\""));
                }
                if *stop {
                    xml.push_str(" stopIfTrue=\"1\"");
                }
                xml.push('>');
                for text in formulas {
                    xml.push_str(&format!(
                        "<{prefix}formula>{}</{prefix}formula>",
                        escape_text(text)
                    ));
                }
            }
            RuleBody::ColorScale(scale) => {
                xml.push('>');
                scale.append_xml(xml, prefix)?;
            }
            RuleBody::DataBar(bar) => {
                xml.push('>');
                bar.append_base(
                    xml,
                    prefix,
                    link.context("missing data-bar extension identifier")?,
                )?;
            }
            RuleBody::IconSet(icons) => {
                xml.push('>');
                icons.append_xml(xml, prefix);
            }
        }
        xml.push_str(&format!("</{prefix}cfRule>"));
        Ok(())
    }
}

fn append_sheet_databars(xml: String, prefix: &str, groups: &str) -> Result<String> {
    if groups.is_empty() {
        return Ok(xml);
    }
    let addition = databar::wrap_sheet_extensions(prefix, groups);
    let doc = Document::parse(&xml)?;
    let root = doc.root_element();
    let extensions = root
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "extLst")))
        .collect::<Vec<_>>();
    ensure!(extensions.len() <= 1, "duplicate worksheet extension lists");
    if let Some(list) = extensions.first() {
        ensure!(
            !list.children().any(|node| node
                .attribute("uri")
                .is_some_and(|uri| uri.eq_ignore_ascii_case(databar::SHEET_EXTENSION))),
            "worksheet already has an x14 conditional-formatting extension"
        );
        let inner = format!("{}{addition}", element_inner(&xml, *list)?);
        replace_node(&xml, *list, &inner, &BTreeMap::new(), &BTreeSet::new())
    } else {
        let container = format!("<{prefix}extLst>{addition}</{prefix}extLst>");
        insert_child_ordered(&xml, "worksheet", &container, None, sheet_order())
    }
}

impl Conditionals {
    fn gap(&mut self, sheet: &str, offset: usize, kind: u16, message: &str) {
        self.gaps += 1;
        eprintln!("conditional-source-gap sheet={sheet:?} source_offset={offset} record={kind:#06x} status=OPEN_SUPPORTED_GAP reason={message:?}");
    }

    pub(super) fn is_empty(&self) -> bool {
        self.source_rules == 0 && self.gaps == 0
    }

    pub(super) fn read(
        stream: &[u8],
        sheets: &[(String, Vec<(u16, usize, usize)>)],
        styles: &WorkbookStyles,
    ) -> Self {
        let mut result = Self::default();
        let links = xls_3d_formula::globals(stream).ok();
        for (sheet, frames) in sheets.iter().skip(1) {
            let count = frames
                .iter()
                .filter(|(kind, _, _)| matches!(*kind, RULE | RULE12))
                .count();
            result.source_rules += count;
            let has_cf12 = frames
                .iter()
                .any(|(kind, _, _)| matches!(*kind, GROUP12 | RULE12));
            let priorities = if has_cf12 {
                direct_priorities(stream, frames)
            } else {
                None
            };
            let mut extensions = BTreeMap::<(u16, u16), Vec<(usize, &[u8])>>::new();
            let mut group_ids = BTreeMap::<u16, usize>::new();
            for &(kind, at, len) in frames {
                let raw = &stream[at + 4..at + 4 + len];
                match kind {
                    GROUP if len >= 4 => *group_ids.entry(word(raw, 2) >> 1).or_default() += 1,
                    EXTENSION if len >= 20 && raw[12..16] == [0; 4] => extensions
                        .entry((word(raw, 16), word(raw, 18)))
                        .or_default()
                        .push((at, raw)),
                    EXTENSION => result.gap(&sheet, at, kind, "unmeasured CFEx record header/type"),
                    _ => {}
                }
            }
            let mut groups = Vec::new();
            let mut claimed = BTreeSet::new();
            let mut ordinal = 0;
            for (i, &(kind, at, len)) in frames.iter().enumerate() {
                if matches!(kind, RULE | RULE12) {
                    ordinal += 1;
                }
                let raw = &stream[at + 4..at + 4 + len];
                let (raw, rule_kind) = match kind {
                    GROUP => (raw, RULE),
                    GROUP12 => match advanced_header(raw) {
                        Ok(group) => (group, RULE12),
                        Err(err) => {
                            result.gap(&sheet, at, kind, &format!("{err:#}"));
                            continue;
                        }
                    },
                    _ => continue,
                };
                let mut range = match header(raw, rule_kind == RULE) {
                    Ok(range) => range,
                    Err(err) => {
                        result.gap(&sheet, at, kind, &format!("{err:#}"));
                        continue;
                    }
                };
                let id = word(raw, 2) >> 1;
                let n = usize::from(word(raw, 0));
                let following = match group_records(frames, i, n, rule_kind) {
                    Ok(records) => records,
                    Err(err) => {
                        result.gap(&sheet, at, kind, &format!("{err:#}"));
                        continue;
                    }
                };
                if let [(RULE, offset, size)] = following {
                    let rule = &stream[offset + 4..offset + 4 + size];
                    if rule.get(6..).is_some_and(dxf::uses_legacy_background) {
                        // The first canonical range also anchors relative formula tokens.
                        super::normalize_areas(&mut range);
                    }
                }
                let mut group = Group {
                    ranges: range
                        .iter()
                        .copied()
                        .map(format_area)
                        .collect::<Vec<_>>()
                        .join(" "),
                    rules: Vec::new(),
                };
                let origin = (range[0][0], range[0][2]);
                for (rule_id, &(_, offset, size)) in following.iter().enumerate() {
                    claimed.insert(offset);
                    let raw = &stream[offset + 4..offset + 4 + size];
                    if rule_kind == RULE12 {
                        let zero_priority = priorities
                            .as_ref()
                            .and_then(|order| order.get(&offset))
                            .copied();
                        let advanced = match raw.get(12) {
                            Some(3) => ColorScale::read(raw, origin, zero_priority)
                                .map(|(priority, body)| (priority, RuleBody::ColorScale(body))),
                            Some(4) => DataBar::read(raw, origin, zero_priority)
                                .map(|(priority, body)| (priority, RuleBody::DataBar(body))),
                            Some(6) => IconSet::read(raw, origin, zero_priority)
                                .map(|(priority, body)| (priority, RuleBody::IconSet(body))),
                            _ => {
                                result.gap(
                                    &sheet,
                                    offset,
                                    RULE12,
                                    "CF12 rule type outside measured color scale, data bar and icon set",
                                );
                                continue;
                            }
                        };
                        match advanced {
                            Ok((priority, body)) => group.rules.push(Rule {
                                priority,
                                body,
                                dxf: "<dxf/>".into(),
                            }),
                            Err(err) => result.gap(&sheet, offset, RULE12, &format!("{err:#}")),
                        }
                        continue;
                    }
                    let extension = extensions.remove(&(id, rule_id as u16));
                    let extension = match extension.as_deref() {
                        None => None,
                        Some([(_, entry)]) if group_ids[&id] == 1 => Some(*entry),
                        _ => {
                            result.gap(&sheet, offset, RULE, "ambiguous CFEx binding");
                            continue;
                        }
                    };
                    match rule(
                        raw,
                        extension,
                        ordinal + rule_id,
                        count,
                        has_cf12,
                        origin,
                        styles,
                        links.as_ref(),
                    ) {
                        Ok(rule) => group.rules.push(rule),
                        Err(err) => result.gap(&sheet, offset, RULE, &format!("{err:#}")),
                    }
                }
                if !group.rules.is_empty() {
                    groups.push(group);
                }
            }
            for (_, binds) in extensions {
                for (at, _) in binds {
                    result.gap(
                        &sheet,
                        at,
                        EXTENSION,
                        "unbound CFEx; legacy rule evaluated independently",
                    );
                }
            }
            for &(kind, at, _) in frames {
                if matches!(kind, RULE | RULE12) && !claimed.contains(&at) {
                    result.gap(
                        &sheet,
                        at,
                        kind,
                        "conditional rule outside a measured group sequence",
                    );
                }
            }
            if !groups.is_empty() {
                result.sheets.push((sheet.clone(), groups));
            }
        }
        result
    }

    pub(super) fn apply(&self, editor: &mut XlsxEditor) -> Result<()> {
        if self.is_empty() {
            return Ok(());
        }
        let mut written = 0;
        let link_salt = RandomState::new();
        if !self.sheets.is_empty() {
            let style_part = editor
                .styles_part
                .clone()
                .context("missing conditional target stylesheet")?;
            let original_styles = part_text(&editor.parts, &style_part)?;
            let mut formats = Formats::new(&original_styles)?;
            let mut edits = Vec::new();
            for (name, groups) in &self.sheets {
                let sheet = editor.sheet(name)?;
                let original = part_text(&editor.parts, &sheet.part)?;
                let doc = Document::parse(&original)?;
                let root = doc.root_element();
                ensure!(
                    root.has_tag_name((MAIN_NS, "worksheet"))
                        && !root
                            .children()
                            .any(|n| n.has_tag_name((MAIN_NS, "conditionalFormatting"))),
                    "unexpected conditional target worksheet or existing conditional rules"
                );
                let p = element_prefix(&original, root)?;
                let mut fragment = String::new();
                let mut sheet_extensions = String::new();
                for group in groups {
                    fragment.push_str(&format!(
                        "<{p}conditionalFormatting sqref=\"{}\">",
                        escape_attr(&group.ranges)
                    ));
                    let mut group_extensions = String::new();
                    for rule in &group.rules {
                        let id = formats.id(&rule.dxf);
                        let link = if let RuleBody::DataBar(bar) = &rule.body {
                            let link = databar::link_id(&link_salt, written);
                            bar.append_extension(&mut group_extensions, &link);
                            Some(link)
                        } else {
                            None
                        };
                        rule.append_xml(&mut fragment, &p, id, link.as_deref())?;
                        written += 1;
                    }
                    fragment.push_str(&format!("</{p}conditionalFormatting>"));
                    if !group_extensions.is_empty() {
                        sheet_extensions.push_str(&format!(
                            "<x14:conditionalFormatting>{group_extensions}<xm:sqref>{}</xm:sqref></x14:conditionalFormatting>",
                            escape_text(&group.ranges)
                        ));
                    }
                }
                let updated =
                    insert_child_ordered(&original, "worksheet", &fragment, None, sheet_order())?;
                edits.push((
                    sheet.part.clone(),
                    append_sheet_databars(updated, &p, &sheet_extensions)?,
                ));
            }
            let style_xml = formats.finish(&original_styles)?;
            editor.set_part_text(&style_part, &style_xml)?;
            for (part, xml) in edits {
                editor.set_part_text(&part, &xml)?;
            }
        }
        eprintln!("conditional-conversion source={} written={written} unwritten={} gap_fields={} fidelity=PARTIAL",
            self.source_rules, self.source_rules - written, self.gaps);
        Ok(())
    }
}

struct Formats<'a> {
    doc: Document<'a>,
    remaining: String,
    original_count: usize,
    new: BTreeMap<String, usize>,
}

impl<'a> Formats<'a> {
    fn new(original: &'a str) -> Result<Self> {
        let doc = Document::parse(original)?;
        let root = doc.root_element();
        ensure!(
            root.has_tag_name((MAIN_NS, "styleSheet"))
                && element_prefix(original, root)?.is_empty(),
            "unexpected conditional stylesheet namespace"
        );
        let tables = root
            .children()
            .filter(|n| n.has_tag_name((MAIN_NS, "dxfs")))
            .collect::<Vec<_>>();
        ensure!(tables.len() <= 1, "duplicate conditional style table");
        let mut original_count = 0;
        if let Some(table) = tables.first() {
            ensure!(
                element_prefix(original, *table)?.is_empty(),
                "prefixed conditional style table"
            );
            original_count = table.children().filter(|n| n.is_element()).count();
            ensure!(
                table
                    .children()
                    .filter(|n| n.is_element())
                    .all(|n| n.has_tag_name((MAIN_NS, "dxf"))),
                "unknown differential style child"
            );
        }
        Ok(Self {
            doc,
            remaining: String::new(),
            original_count,
            new: BTreeMap::new(),
        })
    }

    fn id(&mut self, xml: &str) -> usize {
        if let Some(&id) = self.new.get(xml) {
            return id;
        }
        let id = self.original_count + self.new.len();
        self.new.insert(xml.to_owned(), id);
        self.remaining.push_str(xml);
        id
    }

    fn finish(self, original: &str) -> Result<String> {
        let count = self.original_count + self.new.len();
        if let Some(table) = self
            .doc
            .root_element()
            .children()
            .find(|n| n.has_tag_name((MAIN_NS, "dxfs")))
        {
            let inner = format!("{}{}", element_inner(original, table)?, self.remaining);
            replace_node(
                original,
                table,
                &inner,
                &BTreeMap::from([("count".into(), count.to_string())]),
                &BTreeSet::new(),
            )
        } else {
            let xml = format!("<dxfs count=\"{count}\">{}</dxfs>", self.remaining);
            insert_child_ordered(
                original,
                "styleSheet",
                &xml,
                None,
                &[
                    "numFmts",
                    "fonts",
                    "fills",
                    "borders",
                    "cellStyleXfs",
                    "cellXfs",
                    "cellStyles",
                    "dxfs",
                    "tableStyles",
                    "colors",
                    "extLst",
                ],
            )
        }
    }
}
