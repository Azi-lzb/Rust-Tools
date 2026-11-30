use crate::biff::word;
use crate::phonetics::PhoneticProperties;
use crate::style::StyleRecords;
use anyhow::{ensure, Context, Result};
use std::collections::BTreeMap;

#[derive(Default)]
pub struct SharedRichStrings {
    entries: BTreeMap<u32, SharedEntry>,
    verified_count: Option<u32>,
}

pub struct SharedEntry {
    pub text: String,
    pub rich_runs: Vec<u8>,
    pub phonetics: Option<PhoneticProperties>,
}

impl SharedRichStrings {
    pub fn read(
        records: &[(u16, &[u8])],
        phonetic_styles: Option<&StyleRecords<'_>>,
        omitted: &mut Vec<String>,
    ) -> Self {
        let mut strings = Self::default();
        let mut tables = records
            .iter()
            .enumerate()
            .filter(|(_, (kind, _))| *kind == 0x00fc);
        let Some((index, _)) = tables.next() else {
            strings.verified_count = Some(0);
            return strings;
        };
        if tables.next().is_some() {
            omitted.push("源工作簿有多个共享字符串表，字符格式和索引范围无法可靠核对".into());
            return strings;
        }
        if let Err(error) = strings.read_entries(&records[index..], phonetic_styles, omitted) {
            omitted.push(format!(
                "部分共享字符串的字符格式未迁移，保留可读取的文本：{error:#}"
            ));
        }
        strings
    }

    pub fn get(&self, index: u32) -> Option<&SharedEntry> {
        self.entries.get(&index)
    }

    pub fn definitely_missing(&self, index: u32) -> bool {
        self.verified_count.is_some_and(|count| index >= count)
    }

    fn read_entries(
        &mut self,
        records: &[(u16, &[u8])],
        phonetic_styles: Option<&StyleRecords<'_>>,
        omitted: &mut Vec<String>,
    ) -> Result<()> {
        let header = records[0]
            .1
            .get(..8)
            .context("truncated BIFF8 SST header")?;
        let count = u32::from_le_bytes(header[4..8].try_into()?);
        let mut cursor = Continuations {
            current: &records[0].1[8..],
            next: &records[1..],
        };
        let mut phonetic_omissions = BTreeMap::new();
        for index in 0..count {
            let result = self.read_entry(index, &mut cursor, phonetic_styles);
            match result {
                Ok(Some(error)) => *phonetic_omissions.entry(error.to_string()).or_insert(0) += 1,
                Ok(None) => {}
                Err(error) => {
                    omitted.extend(phonetic_notices(phonetic_omissions));
                    return Err(error).with_context(|| format!("SST entry {index}"));
                }
            }
        }
        if cursor.current.is_empty() && cursor.next.first().is_none_or(|(kind, _)| *kind != 0x003c)
        {
            self.verified_count = Some(count);
        } else {
            omitted.push("共享字符串计数与记录边界不一致，未用其判断单元格索引是否越界".into());
        }
        omitted.extend(phonetic_notices(phonetic_omissions));
        Ok(())
    }

    fn read_entry(
        &mut self,
        index: u32,
        cursor: &mut Continuations<'_>,
        phonetic_styles: Option<&StyleRecords<'_>>,
    ) -> Result<Option<anyhow::Error>> {
        cursor.advance_if_empty()?;
        let header = cursor.take(3)?;
        let units = usize::from(word(header));
        let flags = header[2];
        let rich_runs = if flags & 8 != 0 {
            usize::from(word(cursor.take(2)?))
        } else {
            0
        };
        let extension = if flags & 4 != 0 {
            u32::from_le_bytes(cursor.take(4)?.try_into()?) as usize
        } else {
            0
        };
        let mut text = Vec::new();
        let mut remaining = units;
        let mut wide = flags & 1 != 0;
        while remaining > 0 {
            if cursor.advance_if_empty()? {
                let flag = cursor.take(1)?[0];
                ensure!(flag <= 1, "invalid continued SST character encoding");
                wide = flag == 1;
            }
            let width = if wide { 2 } else { 1 };
            let available = (cursor.current.len() / width).min(remaining);
            ensure!(
                available != 0,
                "partial UTF-16 code unit at the end of an SST record"
            );
            let bytes = cursor.take(available * width)?;
            if rich_runs != 0 || extension != 0 && phonetic_styles.is_some() {
                if wide {
                    text.extend(bytes.chunks_exact(2).map(word));
                } else {
                    text.extend(bytes.iter().copied().map(u16::from));
                }
            }
            remaining -= available;
        }
        let mut runs = Vec::new();
        cursor.consume(rich_runs * 4, |chunk| runs.extend_from_slice(chunk))?;
        let (phonetics, warning) = match (extension, phonetic_styles) {
            (0, _) => (None, None),
            (14 | 16, Some(styles)) => {
                let mut raw = Vec::with_capacity(extension);
                cursor.consume(extension, |chunk| raw.extend_from_slice(chunk))?;
                match PhoneticProperties::empty_extension(&raw, styles) {
                    Ok(properties) => (Some(properties), None),
                    Err(error) => (None, Some(error)),
                }
            }
            (_, styles) => {
                cursor.consume(extension, |_| {})?;
                let reason = if styles.is_some() {
                    "含实际注音文字或未识别的 ExtRst"
                } else {
                    "原简易探针仅保留基础文字"
                };
                (None, Some(anyhow::anyhow!(reason)))
            }
        };
        if !runs.is_empty() || phonetics.is_some() {
            self.entries.insert(
                index,
                SharedEntry {
                    text: String::from_utf16(&text)?,
                    rich_runs: runs,
                    phonetics,
                },
            );
        }
        Ok(warning)
    }
}

fn phonetic_notices(omissions: BTreeMap<String, usize>) -> impl Iterator<Item = String> {
    omissions.into_iter().map(|(reason, count)| {
        format!("共享字符串有 {count} 条注音未迁移，基础文字仍保留：{reason}")
    })
}

struct Continuations<'a> {
    current: &'a [u8],
    next: &'a [(u16, &'a [u8])],
}

impl<'a> Continuations<'a> {
    fn advance_if_empty(&mut self) -> Result<bool> {
        if !self.current.is_empty() {
            return Ok(false);
        }
        let ((kind, data), next) = self.next.split_first().context("truncated SST")?;
        ensure!(
            *kind == 0x003c && !data.is_empty(),
            "missing SST Continue record"
        );
        self.current = data;
        self.next = next;
        Ok(true)
    }

    fn take(&mut self, count: usize) -> Result<&'a [u8]> {
        let (value, rest) = self
            .current
            .split_at_checked(count)
            .context("truncated SST record")?;
        self.current = rest;
        Ok(value)
    }

    fn consume(&mut self, mut count: usize, mut use_chunk: impl FnMut(&[u8])) -> Result<()> {
        while count > 0 {
            self.advance_if_empty()?;
            let size = count.min(self.current.len());
            use_chunk(self.take(size)?);
            count -= size;
        }
        Ok(())
    }
}
