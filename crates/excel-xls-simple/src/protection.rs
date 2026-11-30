use crate::{
    biff::{unicode, word},
    package::{escape_text, SHEET_NS},
};
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use rust_xlsxwriter::utility::row_col_to_cell;
use std::fmt::Write;

#[derive(Default)]
pub struct WorkbookProtection {
    structure: Option<bool>,
    windows: Option<bool>,
    revisions: Option<bool>,
    password: Option<u16>,
    revisions_password: Option<u16>,
    options: Option<u16>,
    write_protected: bool,
    sharing: Option<FileSharing>,
}

struct FileSharing {
    read_only_recommended: bool,
    password: u16,
    user_name: Option<String>,
}

impl WorkbookProtection {
    pub fn repair_optional(&mut self, mut report: impl FnMut(String)) {
        if self.password.unwrap_or(0) != 0
            && self.structure != Some(true)
            && self.windows != Some(true)
        {
            self.password = None;
            report("工作簿保护口令校验值缺少对应的保护标志，未迁移".into());
        }
        if self.revisions_password.unwrap_or(0) != 0 && self.revisions != Some(true) {
            self.revisions_password = None;
            report("修订保护口令校验值缺少对应的保护标志，未迁移".into());
        }
        if self.write_protected
            && self
                .sharing
                .as_ref()
                .is_none_or(|entry| entry.password == 0)
        {
            self.write_protected = false;
            report("写入保留保护缺少口令校验值，未迁移".into());
        }
        if let Some(sharing) = self.sharing.as_mut() {
            if sharing
                .user_name
                .as_deref()
                .is_some_and(|name| escape_text(name).is_err())
            {
                sharing.user_name = None;
                report("写入保留保护的用户名无法写入 XML，已略过用户名".into());
            }
        }
    }

    pub fn read(&mut self, id: u16, data: &[u8]) -> Result<()> {
        match id {
            0x12 => flag(&mut self.structure, data),
            0x19 => flag(&mut self.windows, data),
            0x1af => flag(&mut self.revisions, data),
            0x13 => number(&mut self.password, data),
            0x1bc => number(&mut self.revisions_password, data),
            0x867 => enhanced_options(&mut self.options, data),
            0x86 => {
                ensure!(
                    data.is_empty() && !self.write_protected,
                    "invalid or duplicate BIFF WriteProtect record"
                );
                self.write_protected = true;
                Ok(())
            }
            0x5b => {
                ensure!(self.sharing.is_none(), "duplicate BIFF FileSharing record");
                self.sharing = Some(FileSharing::read(data)?);
                Ok(())
            }
            _ => Ok(()),
        }
        .context("BIFF workbook protection")
    }

    pub fn file_sharing_xml(&self) -> Result<Option<String>> {
        ensure!(
            !self.write_protected
                || self
                    .sharing
                    .as_ref()
                    .is_some_and(|sharing| sharing.password != 0),
            "UNSUPPORTED: BIFF WriteProtect without a write-reservation verifier"
        );
        let Some(sharing) = &self.sharing else {
            return Ok(None);
        };
        if !sharing.read_only_recommended && sharing.password == 0 {
            return Ok(None);
        }
        let mut xml = String::from("<fileSharing");
        if sharing.read_only_recommended {
            attribute(&mut xml, "readOnlyRecommended", 1)?;
        }
        if let Some(user) = &sharing.user_name {
            let user = escape_text(user)
                .context("write-reservation user name is not representable in XML")?
                .replace('"', "&quot;")
                .replace('\t', "&#9;")
                .replace('\n', "&#10;");
            write!(xml, " userName=\"{user}\"")?;
        }
        hash_attribute(&mut xml, "reservationPassword", sharing.password)?;
        xml.push_str("/>");
        Ok(Some(xml))
    }

    pub fn xml(&self) -> Result<Option<String>> {
        let structure = self.structure.unwrap_or(false);
        let windows = self.windows.unwrap_or(false);
        let revisions = self.revisions.unwrap_or(false);
        let password = self.password.unwrap_or(0);
        let revisions_password = self.revisions_password.unwrap_or(0);
        ensure!(
            structure || windows || password == 0,
            "BIFF workbook password without a protected workbook"
        );
        ensure!(
            revisions || revisions_password == 0,
            "BIFF revisions password without protected revisions"
        );
        if !(structure || windows || revisions) {
            return Ok(None);
        }
        let mut xml = String::from("<workbookProtection");
        for (name, state) in [
            ("lockStructure", structure),
            ("lockWindows", windows),
            ("lockRevision", revisions),
        ] {
            if state {
                attribute(&mut xml, name, 1)?;
            }
        }
        hash_attribute(&mut xml, "workbookPassword", password)?;
        hash_attribute(&mut xml, "revisionsPassword", revisions_password)?;
        xml.push_str("/>");
        Ok(Some(xml))
    }
}

impl FileSharing {
    fn read(data: &[u8]) -> Result<Self> {
        ensure!(
            data.len() >= 6 && word(data) <= 1,
            "invalid BIFF FileSharing record"
        );
        let read_only_recommended = word(data) == 1;
        let password = word(&data[2..]);
        let user_name = if password == 0 {
            ensure!(
                data.len() == 6 && word(&data[4..]) == 0,
                "invalid BIFF FileSharing no-password marker"
            );
            None
        } else {
            let count = usize::from(word(&data[4..]));
            let encoding = *data.get(6).context("missing BIFF FileSharing user name")?;
            ensure!(
                (1..=54).contains(&count)
                    && encoding <= 1
                    && data.len() == 7 + count * (1 + usize::from(encoding)),
                "invalid BIFF FileSharing user name"
            );
            Some(unicode(&data[7..], count, encoding)?)
        };
        Ok(Self {
            read_only_recommended,
            password,
            user_name,
        })
    }
}

#[derive(Default)]
pub struct SheetProtection {
    contents: Option<bool>,
    objects: Option<bool>,
    scenarios: Option<bool>,
    password: Option<u16>,
    options: Option<u16>,
    ranges: Vec<ProtectedRange>,
}

struct ProtectedRange {
    name: String,
    ranges: String,
    password: u16,
    security_descriptor: Option<String>,
}

impl SheetProtection {
    pub fn repair_optional(&mut self, workbook: &WorkbookProtection, mut report: impl FnMut(&str)) {
        if self.contents != Some(true) {
            if self.password.unwrap_or(0) != 0
                || self.objects == Some(true)
                || self.scenarios == Some(true)
            {
                self.password = None;
                self.objects = None;
                self.scenarios = None;
                report("缺少工作表保护标志，未迁移孤立的口令校验值或对象保护设置");
            }
            if !self.ranges.is_empty() {
                self.ranges.clear();
                report("工作表未启用保护，未迁移局部编辑权限");
            }
            return;
        }
        if let Some(options) = self.options.or(workbook.options) {
            let mut corrected = options;
            for (bit, locked) in [(1, self.objects), (2, self.scenarios)] {
                if let Some(locked) = locked {
                    corrected = if locked {
                        corrected & !bit
                    } else {
                        corrected | bit
                    };
                }
            }
            if corrected != options {
                self.options = Some(corrected);
                report(
                    "扩展保护选项与独立的对象或方案保护标志冲突，采用独立标志，其余设置保持原样",
                );
            }
        }
    }

    pub fn read(&mut self, id: u16, data: &[u8]) -> Result<()> {
        match id {
            0x12 => flag(&mut self.contents, data),
            0x63 => flag(&mut self.objects, data),
            0xdd => flag(&mut self.scenarios, data),
            0x13 => number(&mut self.password, data),
            0x867 => enhanced_options(&mut self.options, data),
            0x868 if data.len() < 14 => anyhow::bail!("truncated shared feature type"),
            0x868 if word(&data[12..]) == 2 => {
                let range = ProtectedRange::read(data)?;
                let name = range.name.to_uppercase();
                ensure!(
                    !self
                        .ranges
                        .iter()
                        .any(|entry| entry.name.to_uppercase() == name),
                    "duplicate BIFF protected range title"
                );
                self.ranges.push(range);
                Ok(())
            }
            _ => Ok(()),
        }
        .context("BIFF worksheet protection")
    }

    pub fn xml(&self, workbook: &WorkbookProtection) -> Result<Option<String>> {
        let mut xml = self.sheet_settings_xml(workbook)?.unwrap_or_default();
        if !self.ranges.is_empty() {
            xml.push_str("<protectedRanges>");
            for range in &self.ranges {
                let name = escape_text(&range.name)
                    .context("protected range name is not representable in XML")?;
                write!(
                    xml,
                    "<protectedRange name=\"{name}\" sqref=\"{}\"",
                    range.ranges
                )?;
                hash_attribute(&mut xml, "password", range.password)?;
                if let Some(descriptor) = &range.security_descriptor {
                    // The SDDL is generated from numeric fields and fixed keywords.
                    write!(xml, " securityDescriptor=\"{descriptor}\"")?;
                }
                xml.push_str("/>");
            }
            xml.push_str("</protectedRanges>");
        }
        Ok((!xml.is_empty()).then_some(xml))
    }

    fn sheet_settings_xml(&self, workbook: &WorkbookProtection) -> Result<Option<String>> {
        let password = self.password.unwrap_or(0);
        if !self.contents.unwrap_or(false) {
            ensure!(
                password == 0 && self.objects != Some(true) && self.scenarios != Some(true),
                "BIFF worksheet has protection flags without sheet protection"
            );
            return Ok(None);
        }
        // Enhanced Protection records store allowed actions. OOXML stores
        // restrictions, so each allowed bit yields a false XML attribute.
        let options = self.options.or(workbook.options).unwrap_or_else(|| {
            0x4400
                | u16::from(self.objects != Some(true))
                | (u16::from(self.scenarios != Some(true)) << 1)
        });
        for (bit, state) in [(0, self.objects), (1, self.scenarios)] {
            ensure!(
                state.is_none_or(|locked| locked == (options & (1 << bit) == 0)),
                "BIFF worksheet protection options conflict with its object or scenario records"
            );
        }
        let mut xml = String::from("<sheetProtection sheet=\"1\"");
        hash_attribute(&mut xml, "password", password)?;
        for (bit, name) in [
            "objects",
            "scenarios",
            "formatCells",
            "formatColumns",
            "formatRows",
            "insertColumns",
            "insertRows",
            "insertHyperlinks",
            "deleteColumns",
            "deleteRows",
            "selectLockedCells",
            "sort",
            "autoFilter",
            "pivotTables",
            "selectUnlockedCells",
        ]
        .into_iter()
        .enumerate()
        {
            attribute(&mut xml, name, u8::from(options & (1 << bit) == 0))?;
        }
        xml.push_str("/>");
        Ok(Some(xml))
    }
}

impl ProtectedRange {
    fn read(data: &[u8]) -> Result<Self> {
        ensure!(
            data.len() >= 27 && word(data) == 0x0868,
            "invalid BIFF protected range feature header"
        );
        ensure!(
            data[14..19] == [0; 5] && data[21..27] == [0; 6],
            "unsupported BIFF protected range feature fields"
        );
        let count = usize::from(word(&data[19..]));
        let (refs, feature) = data[27..]
            .split_at_checked(count * 8)
            .context("truncated BIFF protected range coordinates")?;
        ensure!(
            count > 0 && feature.len() >= 11,
            "missing BIFF protected range data"
        );
        let flags = u32::from_le_bytes(feature[..4].try_into()?);
        ensure!(flags <= 1, "unsupported BIFF protected range flags");
        let verifier = u32::from_le_bytes(feature[4..8].try_into()?);
        let password = u16::try_from(verifier).context("invalid BIFF protected range verifier")?;
        let name_len = usize::from(word(&feature[8..]));
        let encoding = feature[10];
        ensure!(
            encoding <= 1 && (1..=255).contains(&name_len),
            "UNSUPPORTED: malformed or extended BIFF protected range data"
        );
        let (name, trailing) = feature[11..]
            .split_at_checked(name_len * (1 + usize::from(encoding)))
            .context("truncated BIFF protected range title")?;
        let name = unicode(name, name_len, encoding)?;
        ensure!(
            name.starts_with(|ch: char| ch.is_alphabetic() || matches!(ch, '_' | '\\'))
                && name
                    .chars()
                    .all(|ch| ch.is_alphanumeric() || matches!(ch, ' ' | '_' | '.' | '\\' | '?')),
            "UNSUPPORTED: BIFF protected range title is not valid in Excel OOXML"
        );
        let security_descriptor = if flags == 1 {
            ensure!(
                password != 0,
                "UNSUPPORTED: OOXML cannot enforce a range ACL without a password verifier"
            );
            Some(crate::security_descriptor::from_container(trailing)?)
        } else {
            ensure!(
                trailing.is_empty(),
                "unexpected bytes after BIFF protected range title"
            );
            None
        };
        let mut ranges = Vec::with_capacity(count);
        for coords in refs.chunks_exact(8) {
            let top = word(coords);
            let bottom = word(&coords[2..]);
            let left = word(&coords[4..]);
            let right = word(&coords[6..]);
            ensure!(
                top <= bottom && left <= right && right < 256,
                "invalid BIFF protected range coordinates"
            );
            let first = row_col_to_cell(u32::from(top), left);
            ranges.push(if top == bottom && left == right {
                first
            } else {
                format!("{first}:{}", row_col_to_cell(u32::from(bottom), right))
            });
        }
        Ok(Self {
            name,
            ranges: ranges.join(" "),
            password,
            security_descriptor,
        })
    }
}

fn attribute(xml: &mut String, name: &str, value: u8) -> Result<()> {
    write!(xml, " {name}=\"{value}\"")?;
    Ok(())
}

fn hash_attribute(xml: &mut String, name: &str, value: u16) -> Result<()> {
    if value != 0 {
        write!(xml, " {name}=\"{value:04X}\"")?;
    }
    Ok(())
}

fn number(slot: &mut Option<u16>, data: &[u8]) -> Result<()> {
    ensure!(data.len() == 2, "invalid BIFF protection record length");
    ensure!(slot.is_none(), "duplicate BIFF protection record");
    *slot = Some(word(data));
    Ok(())
}

fn flag(slot: &mut Option<bool>, data: &[u8]) -> Result<()> {
    ensure!(
        data.len() == 2 && word(data) < 2,
        "invalid BIFF protection boolean"
    );
    ensure!(slot.is_none(), "duplicate BIFF protection flag");
    *slot = Some(word(data) == 1);
    Ok(())
}

fn enhanced_options(slot: &mut Option<u16>, data: &[u8]) -> Result<()> {
    ensure!(
        data.len() >= 19 && word(data) == 0x867,
        "invalid BIFF shared feature header"
    );
    if word(&data[12..]) != 2 {
        return Ok(());
    }
    ensure!(data[14] == 1, "invalid BIFF protection header marker");
    match &data[15..] {
        [0, 0, 0, 0] => Ok(()),
        [255, 255, 255, 255, lo, hi, 0, 0] if hi & 0x80 == 0 => number(slot, &[*lo, *hi]),
        _ => anyhow::bail!("UNSUPPORTED: unexpected BIFF enhanced protection flags"),
    }
}

pub fn insert_before(xml: &mut String, before: &[&str], markup: &str) -> Result<()> {
    let parsed = Document::parse(xml)?;
    let node = parsed
        .root_element()
        .children()
        .find(|node| {
            node.tag_name().namespace() == Some(SHEET_NS)
                && before.contains(&node.tag_name().name())
        })
        .context("missing workbook element after protection insertion point")?;
    let index = node.range().start;
    xml.insert_str(index, markup);
    Document::parse(xml).context("validate workbook or worksheet protection XML")?;
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn protected_range_preserves_ace_order_and_rejects_unsafe_acl() -> Result<()> {
        let mut sd = vec![1, 0, 4, 0x90]; // self-relative, DACL present and protected
        sd.extend_from_slice(&[0; 12]);
        sd.extend_from_slice(&20u32.to_le_bytes());
        sd.extend_from_slice(&[2, 0, 48, 0, 2, 0, 0, 0]);
        // Both ACEs apply to the Everyone SID. Keep the full masks, even if
        // overlapping, so that deny-before-allow precedence is preserved.
        for (kind, mask) in [(1, 2u32), (0, 3)] {
            sd.extend_from_slice(&[kind, 0, 20, 0]);
            sd.extend_from_slice(&mask.to_le_bytes());
            sd.extend_from_slice(&[1, 1, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0]);
        }
        let mut feat = vec![0; 27];
        feat[..2].copy_from_slice(&0x0868u16.to_le_bytes());
        feat[12] = 2;
        feat[19] = 1;
        feat.extend_from_slice(&[0, 0, 2, 0, 1, 0, 2, 0]); // B1:C3
        feat.extend_from_slice(&1u32.to_le_bytes());
        feat.extend_from_slice(&0x91a2u32.to_le_bytes());
        feat.extend_from_slice(b"\x05\0\0_Area");
        feat.extend_from_slice(&u32::try_from(sd.len())?.to_le_bytes());
        let sd_start = feat.len();
        feat.extend_from_slice(&sd);

        let mut sheet = SheetProtection::default();
        sheet.read(0x12, &[1, 0])?;
        sheet.read(0x868, &feat)?;
        let xml = format!(
            "<worksheet xmlns=\"{SHEET_NS}\">{}</worksheet>",
            sheet.xml(&WorkbookProtection::default())?.unwrap()
        );
        let doc = Document::parse(&xml)?;
        let range = doc
            .descendants()
            .find(|node| node.has_tag_name((SHEET_NS, "protectedRange")))
            .context("missing protected range")?;
        assert_eq!(range.attribute("name"), Some("_Area"));
        assert_eq!(range.attribute("sqref"), Some("B1:C3"));
        assert_eq!(range.attribute("password"), Some("91A2"));
        assert_eq!(
            range.attribute("securityDescriptor"),
            Some("D:P(D;;0x2;;;S-1-1-0)(A;;0x3;;;S-1-1-0)")
        );

        let mut no_verifier = feat.clone();
        no_verifier[39..43].fill(0);
        assert!(format!(
            "{:#}",
            SheetProtection::default()
                .read(0x868, &no_verifier)
                .unwrap_err()
        )
        .contains("without a password verifier"));
        let mut null_dacl = feat.clone();
        null_dacl[sd_start + 16..sd_start + 20].fill(0);
        assert!(SheetProtection::default().read(0x868, &null_dacl).is_err());
        let mut complex_ace = feat.clone();
        complex_ace[sd_start + 28] = 5;
        assert!(SheetProtection::default()
            .read(0x868, &complex_ace)
            .is_err());
        feat.truncate(feat.len() - 1);
        assert!(SheetProtection::default().read(0x868, &feat).is_err());
        Ok(())
    }
}
