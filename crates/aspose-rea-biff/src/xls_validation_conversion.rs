//! Source-qualified BIFF8 validation import,observed in reports88..90.
//! Ordered rules retain raw expressions separately from their written text.
//! Unsupported fields are diagnosed;this module never evaluates or edits caches.
use crate::{
    biff_records::{self, BiffWorkbook},
    element_prefix, escape_attr, escape_text, insert_child_ordered, part_text, sheet_order,
    XlsxEditor, MAIN_NS,
};
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use std::{collections::BTreeMap, path::Path};

#[path = "xls_conditional_conversion.rs"]
mod conditional;
#[path = "xls_conditional_dxf.rs"]
mod conditional_dxf;

#[derive(Clone)]
struct Expression {
    raw: Vec<u8>,
    text: String,
}
#[derive(Clone)]
struct Rule {
    offset: usize,
    flags: u32,
    messages: [Option<String>; 4],
    expressions: [Option<Expression>; 2],
    areas: Vec<[u16; 4]>,
}
#[derive(Default)]
pub(crate) struct Validations {
    source: usize,
    sheets: Vec<(String, Vec<Rule>)>,
    gaps: usize,
    conditionals: conditional::Conditionals,
}

struct Cursor<'a> {
    data: &'a [u8],
    at: usize,
}
impl<'a> Cursor<'a> {
    fn take(&mut self, n: usize) -> Result<&'a [u8]> {
        let end = self.at.checked_add(n).context("DV field length overflow")?;
        let bytes = self.data.get(self.at..end).context("truncated DV field")?;
        self.at = end;
        Ok(bytes)
    }
    fn word(&mut self) -> Result<u16> {
        Ok(u16::from_le_bytes(self.take(2)?.try_into()?))
    }
    fn message(&mut self, maximum: usize) -> Result<Option<String>> {
        let count = usize::from(self.word()?);
        let flags = self.take(1)?[0];
        ensure!(
            count > 0 && count <= maximum && flags <= 1,
            "UNKNOWN: DV message count/encoding"
        );
        let bytes = self.take(count * (usize::from(flags) + 1))?;
        let text = if flags == 0 {
            bytes.iter().map(|b| char::from(*b)).collect()
        } else {
            let units = bytes
                .chunks_exact(2)
                .map(|b| u16::from_le_bytes([b[0], b[1]]))
                .collect::<Vec<_>>();
            String::from_utf16(&units).context("UNKNOWN: DV unpaired UTF16")?
        };
        if text == "\0" {
            return Ok(None);
        }
        ensure!(
            !text
                .chars()
                .any(|c| (c < ' ' && !matches!(c, '\t' | '\r' | '\n'))
                    || matches!(c, '\u{fffe}' | '\u{ffff}')),
            "UNKNOWN: DV message control/noncharacter"
        );
        Ok(Some(text))
    }
    fn expression(&mut self) -> Result<Vec<u8>> {
        let count = usize::from(self.word()?);
        // Public DVParsedFormula.unused is retained in original source evidence,
        // but is undefined by the format;it is not another expression operand.
        self.take(2)?;
        Ok(self.take(count)?.to_vec())
    }
}

fn label(raw: &[u8]) -> Option<String> {
    // Report88 has a default workbook-scoped custom Lbl. A name's source
    // ordinal is not its scope: do not guess another sheet's local identity,
    // hidden/special-name policy or auxiliary metadata from its spelling.
    if raw.len() < 15 || raw[14] > 1 || raw[..3] != [0; 3] || raw[8..14] != [0; 6] {
        return None;
    }
    let count = usize::from(raw[3]);
    let end = 15 + count * (usize::from(raw[14]) + 1);
    let bytes = raw.get(15..end)?;
    let name = if raw[14] == 0 {
        bytes.iter().map(|b| char::from(*b)).collect()
    } else {
        String::from_utf16(
            &bytes
                .chunks_exact(2)
                .map(|b| u16::from_le_bytes([b[0], b[1]]))
                .collect::<Vec<_>>(),
        )
        .ok()?
    };
    if name.is_empty() {
        None
    } else {
        Some(name)
    }
}

fn normalize_areas(areas: &mut Vec<[u16; 4]>) {
    loop {
        let count = areas.len();
        // Coalesce equal spans on each axis. A merge can expose a matching
        // span on the other axis, so stop when both axes preserve the count.
        for axis in [0, 2] {
            let cross = 2 - axis;
            areas.sort_unstable_by_key(|a| [a[cross], a[cross + 1], a[axis], a[axis + 1]]);
            let mut merged: Vec<[u16; 4]> = Vec::with_capacity(areas.len());
            for &area in areas.iter() {
                if let Some(previous) = merged.last_mut() {
                    if previous[cross..cross + 2] == area[cross..cross + 2]
                        && area[axis] <= previous[axis + 1].saturating_add(1)
                    {
                        previous[axis + 1] = previous[axis + 1].max(area[axis + 1]);
                        continue;
                    }
                }
                merged.push(area);
            }
            *areas = merged;
        }
        if areas.len() == count {
            break;
        }
    }
    areas.sort_unstable_by_key(|&[r0, r1, c0, c1]| [r0, c0, r1, c1]);
}

fn parse_rule(raw: &[u8], offset: usize, names: &BTreeMap<u32, String>) -> Result<Rule> {
    let mut c = Cursor { data: raw, at: 0 };
    let flags = u32::from_le_bytes(c.take(4)?.try_into()?);
    let kind = flags & 15;
    ensure!(
        kind <= 7 && ((flags >> 4) & 7) <= 2,
        "UNKNOWN: DV type/error style"
    );
    ensure!(
        (flags >> 10) & 255 == 0 && flags >> 24 == 0,
        "UNKNOWN: DV IME/reserved bits"
    );
    let operator = (flags >> 20) & 15;
    ensure!(
        matches!(kind, 0 | 3 | 7) || operator <= 7,
        "UNKNOWN: DV operator"
    );
    ensure!(
        flags & 128 == 0 || kind == 3,
        "UNKNOWN: non-list literal lookup flag"
    );
    let messages = [
        c.message(32)?,
        c.message(32)?,
        c.message(255)?,
        c.message(225)?,
    ];
    let first = c.expression()?;
    let second = c.expression()?;
    let count = usize::from(c.word()?);
    ensure!((1..=432).contains(&count), "UNKNOWN: DV range count");
    let mut areas = Vec::with_capacity(count);
    for _ in 0..count {
        let area = [c.word()?, c.word()?, c.word()?, c.word()?];
        ensure!(
            area[0] <= area[1] && area[2] <= area[3] && area[3] < 256,
            "UNKNOWN: DV range bounds"
        );
        areas.push(area);
    }
    ensure!(c.at == raw.len(), "UNKNOWN: DV trailing/ancillary bytes");
    ensure!(
        (kind == 0) == first.is_empty(),
        "UNKNOWN: DV first expression presence"
    );
    let needs_second = !matches!(kind, 0 | 3 | 7) && operator <= 1;
    ensure!(
        needs_second != second.is_empty(),
        "UNKNOWN: DV second expression presence"
    );
    normalize_areas(&mut areas);
    let origin = (areas[0][0], areas[0][2]);
    let decode = |bytes: Vec<u8>, literal: bool| -> Result<Option<Expression>> {
        if bytes.is_empty() {
            return Ok(None);
        }
        let text = crate::xls_validation_formula::render(&bytes, origin, literal, names)?;
        Ok(Some(Expression { raw: bytes, text }))
    };
    let expressions = [
        decode(first, kind == 3 && flags & 128 != 0)?,
        decode(second, false)?,
    ];
    Ok(Rule {
        offset,
        flags,
        messages,
        expressions,
        areas,
    })
}

fn text_attribute(text: &str) -> String {
    let mut result = String::new();
    for (at, ch) in text.char_indices() {
        let tail = &text.as_bytes()[at..];
        if ch == '_'
            && tail.len() >= 7
            && tail[1] == b'x'
            && tail[2..6].iter().all(u8::is_ascii_hexdigit)
            && tail[6] == b'_'
        {
            result.push_str("_x005F_");
        } else if matches!(ch, '\r' | '\n') {
            result.push_str(&format!("_x{:04x}_", u32::from(ch)));
        } else {
            // Fixed normal output retains literal tabs in these attributes.
            // XML-normalized and SDK public views remain separately audited.
            result.push(ch);
        }
    }
    escape_attr(&result)
}

fn reference(row: u16, col: u16) -> String {
    format!(
        "{}{}",
        crate::CellCoord::column_name(u32::from(col) + 1),
        u32::from(row) + 1
    )
}

fn patch(xml: &str, rules: &[Rule]) -> Result<String> {
    let doc = Document::parse(xml).context("parse validation target")?;
    let root = doc.root_element();
    ensure!(
        root.tag_name().name() == "worksheet" && root.tag_name().namespace() == Some(MAIN_NS),
        "validation target worksheet namespace mismatch"
    );
    ensure!(
        !root
            .children()
            .any(|n| n.is_element() && n.tag_name().name() == "dataValidations"),
        "refusing to replace existing validation content"
    );
    let prefix = element_prefix(xml, root)?;
    let name = |local: &str| {
        if prefix.is_empty() {
            local.to_owned()
        } else {
            format!("{prefix}:{local}")
        }
    };
    let mut markup = format!("<{} count=\"{}\">", name("dataValidations"), rules.len());
    for r in rules {
        let kind = r.flags & 15;
        let operator = (r.flags >> 20) & 15;
        markup.push_str(&format!("<{}", name("dataValidation")));
        let error = (r.flags >> 4) & 7;
        if error != 0 {
            markup.push_str(&format!(
                " errorStyle=\"{}\"",
                if error == 1 { "warning" } else { "information" }
            ));
        }
        if kind != 0 {
            markup.push_str(&format!(
                " type=\"{}\"",
                [
                    "none",
                    "whole",
                    "decimal",
                    "list",
                    "date",
                    "time",
                    "textLength",
                    "custom"
                ][kind as usize]
            ));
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
        if let Some(operator) = operators.get(operator as usize).filter(|_| operator != 0) {
            markup.push_str(&format!(" operator=\"{}\"", operator,));
        }
        for (bit, attribute) in [
            (256, "allowBlank"),
            (1 << 18, "showInputMessage"),
            (1 << 19, "showErrorMessage"),
        ] {
            if r.flags & bit != 0 {
                markup.push_str(&format!(" {attribute}=\"1\""));
            }
        }
        if kind == 3 && r.flags & 512 != 0 {
            markup.push_str(" showDropDown=\"1\"");
        }
        for (index, key) in [
            (0, "promptTitle"),
            (2, "prompt"),
            (1, "errorTitle"),
            (3, "error"),
        ] {
            if let Some(text) = &r.messages[index] {
                markup.push_str(&format!(" {key}=\"{}\"", text_attribute(text)));
            }
        }
        let refs = r
            .areas
            .iter()
            .map(|a| {
                let first = reference(a[0], a[2]);
                if a[0] == a[1] && a[2] == a[3] {
                    first
                } else {
                    format!("{first}:{}", reference(a[1], a[3]))
                }
            })
            .collect::<Vec<_>>()
            .join(" ");
        markup.push_str(&format!(" sqref=\"{refs}\">"));
        for (index, expression) in r.expressions.iter().enumerate() {
            if let Some(expression) = expression {
                ensure!(
                    !expression.raw.is_empty(),
                    "DV text without source expression"
                );
                let tag = name(&format!("formula{}", index + 1));
                markup.push_str(&format!("<{tag}>{}</{tag}>", escape_text(&expression.text)));
            }
        }
        markup.push_str(&format!("</{}>", name("dataValidation")));
    }
    markup.push_str(&format!("</{}>", name("dataValidations")));
    let updated = insert_child_ordered(xml, "worksheet", &markup, None, sheet_order())?;
    Document::parse(&updated).context("validate complete imported validation XML")?;
    Ok(updated)
}

fn qualified_dval(
    raw: &[u8],
    stream: &[u8],
    records: &[(u16, usize, usize)],
    rules: usize,
) -> bool {
    if raw.len() != 18 || rules > 65534 {
        return false;
    }
    let field = |at| u32::from_le_bytes(raw[at..at + 4].try_into().unwrap());
    let flags = u16::from_le_bytes([raw[0], raw[1]]);
    if flags & !0x0005 != 0
        || field(2) > u32::from(u16::MAX)
        || field(6) > u32::from(u16::MAX)
        || field(14) as usize != rules
    {
        return false;
    }
    // The selected-cell dropdown recorded by DVal is transient. The fixed
    // reference writes the individual rules and their count to the sheet.
    let id = field(10);
    if id == u32::MAX {
        return true;
    }
    if !(1..=32767).contains(&id) {
        return false;
    }
    let mut matching = records
        .iter()
        .filter(|&&(kind, _, len)| kind == 0x005d && len >= 22)
        .map(|&(_, offset, len)| &stream[offset + 4..offset + 4 + len])
        .filter(|obj| {
            obj[..4] == [0x15, 0, 18, 0] && u32::from(u16::from_le_bytes([obj[6], obj[7]])) == id
        });
    matches!(matching.next(), Some(obj) if obj[4..6] == [0x14, 0] && obj[8..10] == [1, 0x21])
        && matching.next().is_none()
}

impl Validations {
    fn gap(&mut self, sheet: &str, offset: usize, field: &str, raw: &[u8], reason: &str) {
        self.gaps += 1;
        let hex = raw.iter().map(|b| format!("{b:02x}")).collect::<String>();
        eprintln!("validation-source-gap sheet={sheet:?} source_offset={offset} field={field:?} reason={reason:?} source_hex={hex:?} status=UNKNOWN");
    }
    pub(crate) fn is_empty(&self) -> bool {
        // Unsupported-only sources still need the complete source/written/gap
        // summary; an empty write plan does not mean no validation was found.
        self.source == 0 && self.gaps == 0 && self.conditionals.is_empty()
    }
    pub(crate) fn read(input: &Path, workbook: Option<&BiffWorkbook>) -> Result<Self> {
        let mut result = Self::default();
        let Some(book) = workbook else {
            return Ok(result);
        };
        let stream = biff_records::read_workbook_stream(input)?;
        let groups = biff_records::list_worksheet_root_records(&stream)?;
        // Both worksheet rule adapters share the same independently owned source frames.
        result.conditionals = conditional::Conditionals::read(&stream, &groups, &book.styles);
        let globals = &groups.first().context("validation globals missing")?.1;
        let names = globals
            .iter()
            .filter(|r| r.0 == 0x18)
            .enumerate()
            .filter_map(|(i, (_, off, n))| {
                label(&stream[off + 4..off + 4 + n]).map(|s| ((i + 1) as u32, s))
            })
            .collect::<BTreeMap<_, _>>();
        for (sheet, records) in groups.iter().skip(1) {
            let headers = records.iter().filter(|r| r.0 == 0x1b2).collect::<Vec<_>>();
            let entries = records.iter().filter(|r| r.0 == 0x1be).collect::<Vec<_>>();
            result.source += entries.len();
            if entries.is_empty() && headers.is_empty() {
                continue;
            }
            let header_ok = match headers.as_slice() {
                [&(_, at, len)] => qualified_dval(
                    &stream[at + 4..at + 4 + len],
                    &stream,
                    records,
                    entries.len(),
                ),
                _ => false,
            };
            if !header_ok {
                for (_, off, n) in entries {
                    result.gap(
                        sheet,
                        *off,
                        "DVAL context",
                        &stream[off + 4..off + 4 + n],
                        "unqualified DVAL flags/position/object/count or duplicate/missing header",
                    );
                }
                if records.iter().all(|r| r.0 != 0x1be) {
                    for (_, off, n) in headers {
                        result.gap(
                            sheet,
                            *off,
                            "DVAL",
                            &stream[off + 4..off + 4 + n],
                            "header-only source context is not qualified",
                        );
                    }
                }
                continue;
            }
            let mut rules = Vec::new();
            for (_, off, n) in entries {
                let raw = &stream[off + 4..off + 4 + n];
                match parse_rule(raw, *off, &names) {
                    Ok(rule) => {
                        for expression in rule.expressions.iter().flatten() {
                            if expression.raw.len() == 9
                                && expression.raw[0] == 0x1f
                                && expression
                                    .text
                                    .parse::<f64>()
                                    .is_ok_and(|value| !value.is_finite())
                            {
                                result.gap(sheet,rule.offset,"normal public reopen",raw,"finite source literal rounds beyond finite target numeric range;fixed reference reopen qualification remains UNKNOWN");
                            }
                        }
                        rules.push(rule);
                    }
                    Err(error) => result.gap(sheet, *off, "DV", raw, &format!("{error:#}")),
                }
            }
            if !rules.is_empty() {
                result.sheets.push((sheet.clone(), rules));
            }
        }
        Ok(result)
    }
    pub(crate) fn apply(&self, editor: &mut XlsxEditor) -> Result<()> {
        self.conditionals.apply(editor)?;
        let mut edits = Vec::new();
        for (name, rules) in &self.sheets {
            let sheet = editor.sheet(name)?;
            let original = part_text(&editor.parts, &sheet.part)?;
            edits.push((sheet.part.clone(), patch(&original, rules)?));
        }
        // Every source rule and target worksheet is checked before any mutation.
        for (part, xml) in edits {
            editor.set_part_text(&part, &xml)?;
        }
        let written = self
            .sheets
            .iter()
            .map(|(_, rules)| rules.len())
            .sum::<usize>();
        eprintln!("validation-conversion source={} written={written} unwritten={} gap_fields={} fidelity=PARTIAL",self.source,self.source-written,self.gaps);
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn name_identity_does_not_guess_scope_or_special_semantics() {
        let mut raw = vec![0; 16];
        raw[3] = 1;
        raw[15] = b'N';
        assert_eq!(label(&raw).as_deref(), Some("N"));
        for at in [0, 1, 2, 8, 9, 10, 11, 12, 13] {
            let mut unqualified = raw.clone();
            unqualified[at] = 1;
            assert!(label(&unqualified).is_none(), "identity field {at}");
        }
        raw[14] = 1;
        assert!(label(&raw).is_none(), "truncated UTF16 name");
    }
    fn source_rule() -> Vec<u8> {
        // Exact own source rule payload,also independently decoded in report88.
        let hex="01010c00050000496e707574070000496e76616c69640b000056616c756520312e2e31300d00004f7574736964652072616e6765030000001e0100030000001e0a0001000100030001000200";
        hex.as_bytes()
            .chunks_exact(2)
            .map(|b| u8::from_str_radix(std::str::from_utf8(b).unwrap(), 16).unwrap())
            .collect()
    }
    #[test]
    fn truncated_unknown_and_ancillary_validation_bytes_are_rejected() {
        let raw = source_rule();
        assert!(parse_rule(&raw, 0, &BTreeMap::new()).is_ok());
        for n in 0..raw.len() {
            assert!(
                parse_rule(&raw[..n], 0, &BTreeMap::new()).is_err(),
                "prefix{n}"
            );
        }
        let mut tail = raw.clone();
        tail.push(0);
        assert!(parse_rule(&tail, 0, &BTreeMap::new()).is_err());
        let mut ime = raw;
        ime[1] |= 4;
        assert!(parse_rule(&ime, 0, &BTreeMap::new()).is_err());
    }
    #[test]
    fn import_preserves_opaque_cells_and_rejects_existing_or_wrong_namespace() {
        let rule = parse_rule(&source_rule(), 0, &BTreeMap::new()).unwrap();
        let opaque="<s:sheetData><!--keep--><s:row r=\"1\"><s:c r=\"G1\"><s:f>1+2</s:f><s:v/></s:c></s:row></s:sheetData><x:opaque flag=\"keep\"/>";
        let xml=format!("<s:worksheet xmlns:s=\"{MAIN_NS}\" xmlns:x=\"urn:keep\">{opaque}<s:pageMargins/></s:worksheet>");
        let updated = patch(&xml, &[rule.clone()]).unwrap();
        assert!(updated.contains(opaque));
        assert!(
            updated.find("<s:dataValidations").unwrap() < updated.find("<s:pageMargins").unwrap()
        );
        assert!(patch(&updated, &[rule.clone()]).is_err());
        assert!(patch(&xml.replace(MAIN_NS, "urn:other"), &[rule]).is_err());
        assert_eq!(xml,format!("<s:worksheet xmlns:s=\"{MAIN_NS}\" xmlns:x=\"urn:keep\">{opaque}<s:pageMargins/></s:worksheet>"));
    }
}
