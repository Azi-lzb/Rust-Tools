use crate::biff::{Position, formula_record, unicode, word};
use anyhow::{Context, Result, bail, ensure};
use rust_xlsxwriter::utility::row_col_to_cell;
use std::collections::{BTreeMap, BTreeSet};

#[derive(Clone, Copy)]
pub(super) struct Range {
    pub anchor: Position,
    pub end: Position,
}

impl Range {
    fn read(data: &[u8]) -> Result<Self> {
        let data = data.get(..6).context("缺少结果区坐标")?;
        let anchor = (u32::from(word(data)), u32::from(data[4]));
        let end = (u32::from(word(&data[2..])), u32::from(data[5]));
        ensure!(anchor.0 <= end.0 && anchor.1 <= end.1, "结果区坐标无效");
        Ok(Self { anchor, end })
    }

    pub fn address(self) -> String {
        let first = cell_address(self.anchor);
        if self.anchor == self.end {
            first
        } else {
            format!("{first}:{}", cell_address(self.end))
        }
    }

    fn contains(self, (row, col): Position) -> bool {
        (self.anchor.0..=self.end.0).contains(&row) && (self.anchor.1..=self.end.1).contains(&col)
    }

    pub fn positions(self) -> impl Iterator<Item = Position> {
        (self.anchor.0..=self.end.0)
            .flat_map(move |row| (self.anchor.1..=self.end.1).map(move |col| (row, col)))
    }
}

fn cell_address((row, col): Position) -> String {
    row_col_to_cell(row, col as u16)
}

#[derive(Clone)]
pub(super) enum GroupKind {
    Array {
        literal: Option<String>,
    },
    Table {
        row_input: bool,
        first: String,
        second: Option<String>,
    },
}

#[derive(Clone)]
pub(super) struct Group {
    pub range: Range,
    pub kind: GroupKind,
}

impl Group {
    pub fn is_array(&self) -> bool {
        matches!(self.kind, GroupKind::Array { .. })
    }
}

pub(super) struct Definition<'a> {
    pub group: Group,
    pub tokens: Option<&'a [u8]>,
}

pub(super) fn member_anchor(tokens: &[u8]) -> Option<(u8, Position)> {
    let [kind @ (1 | 2), row_lo, row_hi, col, 0] = *tokens else {
        return None;
    };
    Some((
        kind,
        (
            u32::from(u16::from_le_bytes([row_lo, row_hi])),
            u32::from(col),
        ),
    ))
}

pub(super) fn read_definitions<'a>(
    records: &[(u16, &'a [u8])],
    sheet: &str,
    notices: &mut Vec<String>,
) -> BTreeMap<Position, Definition<'a>> {
    let mut groups = BTreeMap::new();
    let mut members = BTreeMap::<(u8, Position), BTreeSet<Position>>::new();
    let mut seen_definitions = BTreeSet::new();
    let mut coordinates = BTreeSet::new();
    let mut duplicates = BTreeSet::new();
    for (index, &(kind, data)) in records.iter().enumerate() {
        if kind == 6 {
            if let Some(header) = data.get(..4) {
                let position = (u32::from(word(header)), u32::from(word(&header[2..])));
                if !coordinates.insert(position) {
                    duplicates.insert(position);
                }
            }
            if let Ok((position, flags, tokens)) = formula_record(data) {
                if flags & 8 == 0 {
                    if let Some(key) = member_anchor(tokens) {
                        members.entry(key).or_default().insert(position);
                    }
                }
            }
            continue;
        }
        let (label, token_kind) = match kind {
            0x0221 => ("数组公式", 1),
            0x0236 => ("模拟运算表", 2),
            _ => continue,
        };
        if let Ok(range) = Range::read(data) {
            seen_definitions.insert((token_kind, range.anchor));
        }
        let parsed = (|| {
            let range = Range::read(data)?;
            let preceding = index
                .checked_sub(1)
                .and_then(|previous| records.get(previous));
            let Some(&(6, body)) = preceding else {
                bail!("缺少紧邻的左上角公式记录");
            };
            let (position, flags, tokens) = formula_record(body)?;
            ensure!(
                position == range.anchor
                    && flags & 8 == 0
                    && member_anchor(tokens) == Some((token_kind, range.anchor)),
                "左上角公式与结果区不符"
            );
            if token_kind == 1 {
                read_array(range, data)
            } else {
                read_table(range, data)
            }
        })();
        match parsed {
            Ok(def) => {
                groups.insert(def.group.range.anchor, (def, label, token_kind));
            }
            Err(error) => {
                let location =
                    Range::read(data).map_or_else(|_| format!("BIFF 记录 {index}"), Range::address);
                notices.push(format!(
                    "{sheet}!{location} 的{label}未迁移，仅保留可读取的原缓存：{error:#}"
                ));
            }
        }
    }
    for (kind, anchor) in members.keys().filter(|key| !seen_definitions.contains(key)) {
        let label = if *kind == 1 {
            "数组公式"
        } else {
            "模拟运算表"
        };
        notices.push(format!(
            "{sheet}!{} 缺少对应的{label}定义，仅保留可读取的原缓存",
            cell_address(*anchor)
        ));
    }
    groups
        .into_iter()
        .filter_map(|(anchor, (definition, label, token_kind))| {
            let range = definition.group.range;
            let expected = ((range.end.0 - anchor.0 + 1) * (range.end.1 - anchor.1 + 1)) as usize;
            if members.get(&(token_kind, anchor)).is_some_and(|positions| {
                positions.len() == expected
                    && positions
                        .iter()
                        .all(|&p| range.contains(p) && !duplicates.contains(&p))
            }) {
                Some((anchor, definition))
            } else {
                notices.push(format!(
                    "{sheet}!{} 的{label}成员不完整或坐标重复，仅保留可读取的原缓存",
                    range.address()
                ));
                None
            }
        })
        .collect()
}

fn read_array(range: Range, data: &[u8]) -> Result<Definition<'_>> {
    let field = data.get(12..).context("数组公式定义截断")?;
    let count = usize::from(word(field.get(..2).context("缺少数组公式长度")?));
    let tokens = field.get(2..2 + count).context("数组公式字符流截断")?;
    ensure!(!tokens.is_empty(), "数组公式为空");
    let extra = &field[2 + count..];
    let literal = if matches!(tokens, [0x20 | 0x40 | 0x60, _, _, _, _, _, _, _]) {
        Some(read_array_literal(extra)?)
    } else {
        ensure!(extra.is_empty(), "数组表达式含未支持的附加操作数");
        None
    };
    Ok(Definition {
        group: Group {
            range,
            kind: GroupKind::Array { literal },
        },
        tokens: Some(tokens),
    })
}

fn read_array_literal(mut data: &[u8]) -> Result<String> {
    let dims = data.get(..3).context("数组常量缺少维度")?;
    let columns = usize::from(dims[0]) + 1;
    let rows = usize::from(word(&dims[1..])) + 1;
    data = &data[3..];
    ensure!(rows * columns <= data.len() / 4, "数组常量元素不足");
    let mut result = String::from("{");
    for i in 0..rows * columns {
        if i != 0 {
            result.push(if i % columns == 0 { ';' } else { ',' });
        }
        let (&kind, rest) = data.split_first().context("数组常量缺少元素")?;
        data = rest;
        if kind == 2 {
            let header = data.get(..3).context("数组常量字符串截断")?;
            let count = usize::from(word(header));
            let text = unicode(&data[3..], count, header[2])?;
            result.push('"');
            result.push_str(&text.replace('"', "\"\""));
            result.push('"');
            data = &data[3 + count * (usize::from(header[2]) + 1)..];
            continue;
        }
        let value = data.get(..8).context("数组常量元素截断")?;
        match kind {
            1 => {
                let number = crate::finite(f64::from_le_bytes(value.try_into()?))?;
                result.push_str(&number.to_string());
            }
            4 if matches!(value[0], 0 | 1) => {
                result.push_str(if value[0] == 1 { "TRUE" } else { "FALSE" })
            }
            0x10 => result.push_str(crate::biff_names::error_literal(value[0])?),
            _ => bail!("不支持的数组常量元素类型 {kind:#04x}"),
        }
        data = &data[8..];
    }
    ensure!(data.is_empty(), "数组常量含多余数据");
    result.push('}');
    Ok(result)
}

fn read_table(range: Range, data: &[u8]) -> Result<Definition<'_>> {
    ensure!(
        data.len() == 16 && range.anchor.0 > 0 && range.anchor.1 > 0,
        "模拟运算表定义长度或位置无效"
    );
    let flags = word(&data[6..]);
    let two_inputs = flags & 8 != 0;
    ensure!(
        flags & 0x10 == 0 && (!two_inputs || flags & 0x20 == 0),
        "模拟运算表引用了已删除的输入单元格"
    );
    let input = |offset| -> Result<String> {
        let row = u32::from(word(&data[offset..]));
        let col = u32::from(word(&data[offset + 2..]));
        ensure!(
            col < 256 && !range.contains((row, col)),
            "模拟运算表输入坐标无效"
        );
        Ok(cell_address((row, col)))
    };
    Ok(Definition {
        group: Group {
            range,
            kind: GroupKind::Table {
                row_input: !two_inputs && flags & 4 != 0,
                first: input(8)?,
                second: two_inputs.then(|| input(12)).transpose()?,
            },
        },
        tokens: None,
    })
}

#[cfg(test)]
mod tests {
    use crate::biff::{write_fixture_formats, write_record};
    use anyhow::{Context, Result};
    use std::io::{Cursor, Read, Write};
    use std::path::Path;

    #[test]
    fn extended_preserves_array_string_cache_and_keeps_missing_results_blank() -> Result<()> {
        let mut stream = Vec::new();
        let mut bof = [0; 16];
        bof[..4].copy_from_slice(&[0, 6, 5, 0]);
        write_record(&mut stream, 0x0809, &bof)?;
        write_fixture_formats(&mut stream, 0)?;
        let sheet_offset = stream.len() + 4;
        write_record(&mut stream, 0x0085, b"\0\0\0\0\0\0\x04\0Data")?;
        write_record(&mut stream, 0x000a, &[])?;
        let sheet_start = u32::try_from(stream.len())?;
        stream[sheet_offset..sheet_offset + 4].copy_from_slice(&sheet_start.to_le_bytes());
        bof[2] = 0x10;
        write_record(&mut stream, 0x0809, &bof)?;
        let mut member = [0u8; 27];
        member[2] = 1;
        member[12..14].fill(255); // String cache follows the array definition.
        member[20..].copy_from_slice(&[5, 0, 1, 0, 0, 1, 0]);
        write_record(&mut stream, 0x0006, &member)?;
        let mut array = vec![0; 14];
        array[2] = 1;
        array[4..6].fill(1);
        array[12] = 9;
        array.extend([0x45, 0, 0, 1, 0, 0, 0xc0, 0, 0xc0]); // A1:A2
        write_record(&mut stream, 0x0221, &array)?;
        write_record(&mut stream, 0x0207, b"\x03\0\x00001")?;
        member[0] = 1;
        member[6..14].copy_from_slice(&f64::NAN.to_le_bytes());
        write_record(&mut stream, 0x0006, &member)?;

        // An incomplete B5:B6 group remains a cache-only B5 in the output.
        member[0] = 4;
        member[23] = 4;
        member[6..14].copy_from_slice(&27.0f64.to_le_bytes());
        write_record(&mut stream, 0x0006, &member)?;
        array[0] = 4;
        array[2] = 5;
        write_record(&mut stream, 0x0221, &array)?;
        write_record(&mut stream, 0x000a, &[])?;

        let mut input =
            cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))?;
        input.create_stream("/Workbook")?.write_all(&stream)?;
        input.flush()?;
        let bytes = input.into_inner().into_inner();
        let source = Path::new("source.xls");
        let target = Path::new("output.xlsx");
        assert!(crate::convert(&bytes, source, target, false).is_err());
        let (output, notices) = crate::convert(&bytes, source, target, true)?;

        let mut archive = zip::ZipArchive::new(Cursor::new(output))?;
        let mut xml = String::new();
        archive
            .by_name("xl/worksheets/sheet1.xml")?
            .read_to_string(&mut xml)?;
        let document = roxmltree::Document::parse(&xml)?;
        let cell = |address: &str| {
            document
                .descendants()
                .find(|node| node.has_tag_name("c") && node.attribute("r") == Some(address))
        };
        let anchor = cell("B1").context("array anchor missing")?;
        let formula = anchor
            .children()
            .find(|node| node.has_tag_name("f"))
            .context("array formula missing")?;
        assert_eq!(formula.attribute("t"), Some("array"));
        assert_eq!(formula.attribute("ref"), Some("B1:B2"));
        assert_eq!(formula.text(), Some("A1:A2"));
        assert_eq!(anchor.attribute("t"), Some("str"));
        assert!(
            anchor
                .children()
                .any(|node| node.has_tag_name("v") && node.text() == Some("001"))
        );
        assert!(!cell("B2").is_some_and(|cell| cell.children().any(|node| node.has_tag_name("v"))));
        let fallback = cell("B5").context("saved fallback cache missing")?;
        assert!(!fallback.children().any(|node| node.has_tag_name("f")));
        assert!(
            fallback
                .children()
                .any(|node| node.has_tag_name("v") && node.text() == Some("27"))
        );
        assert!(
            notices
                .iter()
                .any(|notice| notice.contains("Data!B2 的公式组缓存缺失"))
        );
        assert!(
            notices
                .iter()
                .any(|notice| notice.contains("Data!B5:B6 的数组公式成员不完整"))
        );
        Ok(())
    }
}
