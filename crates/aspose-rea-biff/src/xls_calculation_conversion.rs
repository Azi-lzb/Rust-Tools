//! BIFF8 calculation metadata, independent of formula syntax and cached values.
//!
//! Record layouts: MS-XLS CalcMode, CalcCount, CalcDelta, Iteration and SaveRecalc.
//! Conversion policy is bounded by the frozen .NET references in reports 22/29.
use crate::{
    biff_records, element_inner, part_text, upsert_root_child, workbook_order, XlsxEditor,
};
use anyhow::{bail, ensure, Context, Result};
use std::{
    collections::{BTreeMap, BTreeSet},
    path::Path,
};

#[derive(Clone, Copy, Debug, PartialEq)]
enum Mode {
    Manual,
    Automatic,
    AutomaticExceptTables,
}

#[derive(Clone, Copy, Debug)]
struct Observed<T> {
    value: T,
    offset: usize,
}

#[derive(Debug, Default)]
pub(crate) struct CalculationSettings {
    mode: Option<Observed<Mode>>,
    iterate: Option<Observed<bool>>,
    count: Option<Observed<u16>>,
    // Bits preserve source distinctions until their serialization is qualified.
    delta: Option<Observed<u64>>,
    on_save: Option<Observed<bool>>,
}

fn observe<T: Copy + PartialEq>(
    slot: &mut Option<Observed<T>>,
    value: T,
    offset: usize,
    field: &str,
) -> Result<()> {
    if let Some(previous) = slot {
        ensure!(previous.value == value,
            "UNKNOWN: conflicting BIFF calculation {field} at offsets {} and {offset}; loader precedence is unqualified", previous.offset);
    } else {
        *slot = Some(Observed { value, offset });
    }
    Ok(())
}

fn scalar(raw: &[u8], offset: usize) -> Result<i16> {
    ensure!(
        raw.len() == 2,
        "invalid calculation scalar length at {offset}"
    );
    Ok(i16::from_le_bytes([raw[0], raw[1]]))
}

fn boolean(raw: &[u8], offset: usize) -> Result<bool> {
    match scalar(raw, offset)? {
        0 => Ok(false),
        1 => Ok(true),
        _ => bail!("invalid calculation Boolean at {offset}"),
    }
}

pub(crate) fn read(path: &Path) -> Result<Option<CalculationSettings>> {
    let settings = parse(&biff_records::read_workbook_stream(path)?)?;
    if let Some(settings) = &settings {
        settings.validate_policy()?;
    }
    Ok(settings)
}

impl CalculationSettings {
    fn validate_policy(&self) -> Result<()> {
        ensure!(
            self.count.is_none() && self.delta.is_none() || self.iterate.is_some(),
            "UNKNOWN: iteration parameters without a qualified Iteration record"
        );
        if self.iterate.is_some_and(|setting| setting.value) {
            ensure!(self.count.is_some() && self.delta.is_some(),
                "UNKNOWN: enabled iteration with absent parameters; SDK default inference is unqualified");
        }
        Ok(())
    }
}

fn parse(stream: &[u8]) -> Result<Option<CalculationSettings>> {
    ensure!(stream.len() >= 8, "short calculation metadata stream");
    ensure!(
        u16::from_le_bytes([stream[0], stream[1]]) == 0x0809,
        "calculation metadata requires BOF"
    );
    if u16::from_le_bytes([stream[4], stream[5]]) != 0x0600 {
        return Ok(None);
    }
    let mut settings = CalculationSettings::default();
    let mut stack = Vec::new();
    let mut at = 0;
    while at < stream.len() {
        // Inspect a constant-size prefix before testing a possible padding tail.
        // Scanning the entire suffix for every ordinary record is quadratic.
        if stream[at..].iter().take(4).all(|byte| *byte == 0)
            && stream[at..].iter().all(|byte| *byte == 0)
        {
            break;
        }
        ensure!(
            stream.len() - at >= 4,
            "truncated calculation record header at {at}"
        );
        let id = u16::from_le_bytes([stream[at], stream[at + 1]]);
        let size = usize::from(u16::from_le_bytes([stream[at + 2], stream[at + 3]]));
        let start = at + 4;
        let end = start
            .checked_add(size)
            .context("calculation record length overflow")?;
        ensure!(end <= stream.len(), "truncated calculation record at {at}");
        let raw = &stream[start..end];
        match id {
            0x0809 => {
                ensure!(
                    raw.len() >= 4 && raw[0..2] == [0, 6],
                    "unqualified calculation BOF at {at}"
                );
                stack.push(u16::from_le_bytes([raw[2], raw[3]]));
            }
            0x000a => {
                stack.pop().context("calculation EOF without BOF")?;
            }
            0x000c | 0x000d | 0x0010 | 0x0011 | 0x005f => {
                ensure!(
                    matches!(stack.last(), Some(0x0005 | 0x0010)),
                    "UNKNOWN: calculation record {id:#06x} in unqualified substream at {at}"
                );
                match id {
                    0x000c => {
                        let value = scalar(raw, at)?;
                        ensure!(value >= 1, "invalid CalcCount at {at}");
                        observe(&mut settings.count, value as u16, at, "iterateCount")?;
                    }
                    0x000d => {
                        let value = match scalar(raw, at)? {
                            0 => Mode::Manual,
                            1 => Mode::Automatic,
                            2 => Mode::AutomaticExceptTables,
                            _ => bail!("invalid CalcMode at {at}"),
                        };
                        observe(&mut settings.mode, value, at, "calcMode")?;
                    }
                    0x0010 => {
                        let bytes: [u8; 8] =
                            raw.try_into().context("CalcDelta must have eight bytes")?;
                        let value = f64::from_le_bytes(bytes);
                        ensure!(
                            value.is_finite() && value >= 0.0,
                            "invalid CalcDelta at {at}"
                        );
                        observe(&mut settings.delta, value.to_bits(), at, "iterateDelta")?;
                    }
                    0x0011 => observe(&mut settings.iterate, boolean(raw, at)?, at, "iterate")?,
                    0x005f => observe(&mut settings.on_save, boolean(raw, at)?, at, "calcOnSave")?,
                    _ => unreachable!(),
                }
            }
            _ => {}
        }
        at = end;
    }
    ensure!(stack.is_empty(), "unclosed calculation BOF substream");
    ensure!(
        settings.on_save.is_none() || settings.mode.is_some(),
        "UNKNOWN: SaveRecalc without a qualified CalcMode; serialization applicability is unproved"
    );
    Ok(Some(settings))
}

impl XlsxEditor {
    pub(crate) fn preserve_calculation_settings(
        &mut self,
        settings: &CalculationSettings,
    ) -> Result<()> {
        settings.validate_policy()?;
        let mut attrs = BTreeMap::new();
        let mut remove = BTreeSet::new();
        let mut set = |field: &str, value: Option<String>| {
            if let Some(value) = value {
                attrs.insert(field.to_owned(), value);
            } else {
                remove.insert(field.to_owned());
            }
        };
        if let Some(mode) = settings.mode {
            set(
                "calcMode",
                match mode.value {
                    Mode::Manual => Some("manual".to_owned()),
                    Mode::Automatic => None,
                    Mode::AutomaticExceptTables => Some("autoNoTable".to_owned()),
                },
            );
        }
        if let Some(iterate) = settings.iterate {
            set("iterate", iterate.value.then(|| "1".to_owned()));
        }
        if settings.count.is_some() || settings.delta.is_some() {
            let enabled = settings
                .iterate
                .context("UNKNOWN: iteration parameters without a qualified Iteration record")?
                .value;
            if let Some(count) = settings.count {
                set("iterateCount", enabled.then(|| count.value.to_string()));
            }
            if let Some(delta) = settings.delta {
                set(
                    "iterateDelta",
                    if enabled {
                        Some(crate::calculation_lexical::delta(f64::from_bits(
                            delta.value,
                        ))?)
                    } else {
                        None
                    },
                );
            }
        }
        if let Some(on_save) = settings.on_save {
            let manual = settings.mode.is_some_and(|mode| mode.value == Mode::Manual);
            set(
                "calcOnSave",
                (manual && !on_save.value).then(|| "0".to_owned()),
            );
        }
        // These describe the target's saved metadata, not a computation result.
        // Source/getter/output boundaries are fixed by recalculation-state-001.
        if let Some(mode) = settings.mode {
            set("calcId", None);
            set(
                "fullCalcOnLoad",
                (mode.value == Mode::Automatic).then(|| "1".to_owned()),
            );
            if let Some(on_save) = settings.on_save {
                set(
                    "calcCompleted",
                    (mode.value == Mode::Manual && !on_save.value).then(|| "0".to_owned()),
                );
            }
        }
        if attrs.is_empty() && remove.is_empty() {
            return Ok(());
        }
        let xml = part_text(&self.parts, &self.workbook_part)?;
        let document =
            roxmltree::Document::parse(&xml).context("parse calculation workbook XML")?;
        let nodes = document
            .root_element()
            .children()
            .filter(|node| {
                node.is_element()
                    && node.tag_name().name() == "calcPr"
                    && node.tag_name().namespace() == Some(crate::MAIN_NS)
            })
            .collect::<Vec<_>>();
        ensure!(nodes.len() <= 1, "duplicate calcPr nodes");
        let inner = nodes
            .first()
            .map(|node| element_inner(&xml, *node))
            .transpose()?
            .unwrap_or_default();
        let updated = upsert_root_child(&xml, "calcPr", &attrs, &remove, &inner, workbook_order())?;
        self.set_part_text(&self.workbook_part.clone(), &updated)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    fn record(id: u16, payload: &[u8]) -> Vec<u8> {
        [
            id.to_le_bytes().as_slice(),
            (payload.len() as u16).to_le_bytes().as_slice(),
            payload,
        ]
        .concat()
    }
    fn sheet(records: Vec<Vec<u8>>) -> Vec<u8> {
        [
            record(0x0809, &[0, 6, 16, 0]),
            records.concat(),
            record(10, &[]),
        ]
        .concat()
    }
    #[test]
    fn manual_and_automatic_except_tables_use_biff_not_dotnet_numbers() {
        for (raw, expected) in [
            (0, Mode::Manual),
            (1, Mode::Automatic),
            (2, Mode::AutomaticExceptTables),
        ] {
            let data = sheet(vec![record(13, &i16::to_le_bytes(raw))]);
            assert_eq!(parse(&data).unwrap().unwrap().mode.unwrap().value, expected);
        }
    }
    #[test]
    fn conflicting_worksheet_settings_stop_without_precedence_guess() {
        let data = [
            sheet(vec![record(13, &[0, 0])]),
            sheet(vec![record(13, &[1, 0])]),
        ]
        .concat();
        assert!(parse(&data)
            .unwrap_err()
            .to_string()
            .contains("UNKNOWN: conflicting"));
    }
    #[test]
    fn invalid_scalar_and_nonfinite_delta_are_rejected() {
        for (id, raw) in [
            (12, vec![0, 0]),
            (13, vec![3, 0]),
            (17, vec![2, 0]),
            (16, f64::NAN.to_le_bytes().to_vec()),
            (16, (-1f64).to_le_bytes().to_vec()),
        ] {
            assert!(parse(&sheet(vec![record(id, &raw)])).is_err());
        }
    }
    #[test]
    fn padding_is_allowed_but_open_or_truncated_substream_is_not() {
        let valid = [sheet(vec![record(13, &[0, 0])]), vec![0; 3]].concat();
        assert!(parse(&valid).is_ok());
        assert!(parse(&record(0x0809, &[0, 6, 16, 0])).is_err());
        assert!(parse(&[record(0x0809, &[0, 6, 16, 0]), vec![13, 0, 2]].concat()).is_err());
    }
    #[test]
    fn delta_zero_and_limit_count_keep_source_bits() {
        let bits = 1e-9f64.to_bits();
        let data = sheet(vec![
            record(12, &32767i16.to_le_bytes()),
            record(16, &bits.to_le_bytes()),
        ]);
        let settings = parse(&data).unwrap().unwrap();
        assert_eq!(settings.count.unwrap().value, 32767);
        assert_eq!(settings.delta.unwrap().value, bits);
    }
    #[test]
    fn metadata_patch_changes_qualified_state_and_keeps_unmodeled_fields_and_parts() {
        let xml = format!(
            r#"<workbook xmlns="{}" xmlns:e="urn:example"><calcPr calcId="7" fullCalcOnLoad="1" fullPrecision="0" forceFullCalc="1"><e:unknown value="keep"/></calcPr></workbook>"#,
            crate::MAIN_NS
        );
        let mut editor = XlsxEditor {
            source: std::path::PathBuf::new(),
            parts: vec![
                crate::Part {
                    name: "xl/workbook.xml".to_owned(),
                    bytes: xml.into_bytes(),
                    compression: zip::CompressionMethod::Stored,
                    is_dir: false,
                },
                crate::Part {
                    name: "xl/worksheets/sheet1.xml".to_owned(),
                    bytes: b"formula/cache bytes remain".to_vec(),
                    compression: zip::CompressionMethod::Stored,
                    is_dir: false,
                },
            ],
            workbook_part: "xl/workbook.xml".to_owned(),
            styles_part: None,
            shared_strings_part: None,
            sheets: Vec::new(),
            dimension_bounds: BTreeMap::new(),
        };
        let settings = parse(&sheet(vec![record(13, &[0, 0]), record(95, &[0, 0])]))
            .unwrap()
            .unwrap();
        editor.preserve_calculation_settings(&settings).unwrap();
        let xml = part_text(&editor.parts, "xl/workbook.xml").unwrap();
        let document = roxmltree::Document::parse(&xml).unwrap();
        let calc = document.root_element().first_element_child().unwrap();
        assert_eq!(calc.attribute("calcMode"), Some("manual"));
        assert_eq!(calc.attribute("calcOnSave"), Some("0"));
        assert_eq!(calc.attribute("calcId"), None);
        assert_eq!(calc.attribute("fullCalcOnLoad"), None);
        assert_eq!(calc.attribute("calcCompleted"), Some("0"));
        assert_eq!(calc.attribute("fullPrecision"), Some("0"));
        assert_eq!(calc.attribute("forceFullCalc"), Some("1"));
        assert_eq!(
            calc.first_element_child().unwrap().attribute("value"),
            Some("keep")
        );
        assert_eq!(editor.parts[1].bytes, b"formula/cache bytes remain");
    }
}
