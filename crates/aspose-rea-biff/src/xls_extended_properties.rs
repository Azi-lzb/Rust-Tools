//! Observed XLS scalar mappings to the OOXML application properties part.
use super::{patch_group, PropertySet, EP};
use anyhow::Result;
use std::collections::BTreeMap;

#[derive(Debug, Default)]
enum SourceField<T> {
    #[default]
    Absent,
    Value(T),
    Unqualified,
}

#[derive(Debug, Default)]
pub(super) struct ExtendedScalars {
    application_version: SourceField<i32>,
    document_security: SourceField<i32>,
    scale_crop: SourceField<bool>,
    links_up_to_date: SourceField<bool>,
    shared: SourceField<bool>,
    hyperlinks_changed: SourceField<bool>,
}

impl ExtendedScalars {
    pub(super) fn read_set(&mut self, set: PropertySet, fields: &BTreeMap<usize, &[u8]>) {
        match set {
            PropertySet::Summary => self.document_security = read(fields, 19, "DocSecurity", i4),
            PropertySet::Document => {
                self.application_version = read(fields, 23, "AppVersion", i4);
                self.scale_crop = read(fields, 11, "ScaleCrop", boolean);
                self.links_up_to_date = read(fields, 16, "LinksUpToDate", boolean);
                self.shared = read(fields, 19, "SharedDoc", boolean);
                self.hyperlinks_changed = read(fields, 22, "HyperlinksChanged", boolean);
            }
        }
    }

    pub(super) fn unqualified_set(&mut self, set: PropertySet) {
        match set {
            PropertySet::Summary => self.document_security = SourceField::Unqualified,
            PropertySet::Document => {
                self.application_version = SourceField::Unqualified;
                self.scale_crop = SourceField::Unqualified;
                self.links_up_to_date = SourceField::Unqualified;
                self.shared = SourceField::Unqualified;
                self.hyperlinks_changed = SourceField::Unqualified;
            }
        }
    }

    pub(super) fn apply(&self, app: &str) -> Result<String> {
        let version = match self.application_version {
            SourceField::Value(value) if value >> 16 >= 12 => {
                Some(format!("{}.{:04}", value >> 16, value & 0xffff))
            }
            SourceField::Absent | SourceField::Value(_) => Some("14.0300".to_owned()),
            SourceField::Unqualified => None,
        };
        let security = match self.document_security {
            SourceField::Value(value) => Some(value.to_string()),
            SourceField::Absent => Some("0".to_owned()),
            SourceField::Unqualified => None,
        };
        let app = patch_group(
            app,
            [
                (EP, "AppVersion", version.map(|v| element("AppVersion", &v))),
                (
                    EP,
                    "DocSecurity",
                    security.map(|v| element("DocSecurity", &v)),
                ),
                bool_element("ScaleCrop", &self.scale_crop),
            ],
            |node| {
                node.is_element()
                    && matches!(
                        node.tag_name().name(),
                        "HeadingPairs" | "TitlesOfParts" | "Template" | "Manager" | "Company"
                    )
            },
        )?;
        patch_group(
            &app,
            [
                bool_element("LinksUpToDate", &self.links_up_to_date),
                bool_element("SharedDoc", &self.shared),
                bool_element("HyperlinksChanged", &self.hyperlinks_changed),
            ],
            |_| false,
        )
    }
}

fn read<T>(
    fields: &BTreeMap<usize, &[u8]>,
    id: usize,
    name: &str,
    decode: fn(&[u8]) -> Option<T>,
) -> SourceField<T> {
    let Some(raw) = fields.get(&id) else {
        return SourceField::Absent;
    };
    match decode(raw) {
        Some(value) => SourceField::Value(value),
        None => {
            eprintln!("document-scalar-unqualified field={name} property_id={id}");
            SourceField::Unqualified
        }
    }
}

fn i4(raw: &[u8]) -> Option<i32> {
    match raw {
        [3, 0, 0, 0, a, b, c, d, ..] => Some(i32::from_le_bytes([*a, *b, *c, *d])),
        _ => None,
    }
}

fn boolean(raw: &[u8]) -> Option<bool> {
    match raw {
        [11, 0, 0, 0, lo, hi, 0, 0, ..] => Some(*lo != 0 || *hi != 0),
        _ => None,
    }
}

fn bool_element(
    name: &'static str,
    value: &SourceField<bool>,
) -> (&'static str, &'static str, Option<String>) {
    let markup = match value {
        SourceField::Value(value) => Some(element(name, if *value { "true" } else { "false" })),
        SourceField::Absent => Some(String::new()),
        SourceField::Unqualified => None,
    };
    (EP, name, markup)
}

fn element(name: &str, value: &str) -> String {
    format!("<{name}>{value}</{name}>")
}
