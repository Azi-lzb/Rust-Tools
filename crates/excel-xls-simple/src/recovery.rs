//! Static recovery for the extended conversion profile when fidelity conversion cannot finish.

use crate::package::{self, CellPatch, Patches};
use anyhow::{Context, Result, ensure};
use calamine::{Data, Reader, SheetType, SheetVisible, Xls};
use rust_xlsxwriter::{Format, Workbook, utility::row_col_to_cell};
use std::collections::{BTreeMap, BTreeSet};
use std::io::Cursor;

pub(super) fn value_copy(
    bytes: &[u8],
    decoding_copy: Option<&[u8]>,
    macro_enabled: bool,
    reason: anyhow::Error,
) -> Result<(Vec<u8>, Vec<String>)> {
    let mut input = Xls::new(Cursor::new(decoding_copy.unwrap_or(bytes)))
        .or_else(|error| {
            if decoding_copy.is_some() {
                Xls::new(Cursor::new(bytes))
            } else {
                Err(error)
            }
        })
        .with_context(|| format!("保真转换失败，且无法读取静态恢复数据：{reason:#}"))?;
    let mut notices = vec![format!(
        "已生成静态恢复副本：{}。仅保留可读取的单元格值和已保存的公式缓存；公式、名称、合并、原有样式、打印设置及对象未迁移，请人工核对。",
        reason.root_cause()
    )];
    if macro_enabled {
        notices.push("静态恢复副本为 XLSM，但不含 VBA 项目或宏绑定".to_owned());
    }

    let mut output = Workbook::new();
    let mut patches = Patches::new();
    let date = Format::new().set_num_format("yyyy-mm-dd hh:mm:ss");
    let duration = Format::new().set_num_format("[h]:mm:ss");
    let sheet_inventory = input.sheets_metadata().to_vec();
    let reserved = sheet_inventory
        .iter()
        .map(|sheet| sheet.name.to_uppercase())
        .collect::<BTreeSet<_>>();
    let mut written_names = BTreeSet::new();
    let mut count = 0;
    let mut renamed = 0;
    let mut active = false;
    for metadata in sheet_inventory {
        let name = metadata.name;
        if !matches!(
            metadata.typ,
            SheetType::WorkSheet | SheetType::MacroSheet | SheetType::DialogSheet
        ) {
            notices.push(format!("「{name}」没有可恢复的普通单元格，未迁移该标签"));
            continue;
        }
        if !written_names.insert(name.to_uppercase()) {
            notices.push(format!(
                "工作表「{name}」重名，无法从读取结果区分，已略过重复项"
            ));
            continue;
        }
        let cells = match input.worksheet_range(&name) {
            Ok(cells) => cells,
            Err(error) => {
                notices.push(format!("工作表「{name}」未恢复：{error}"));
                continue;
            }
        };
        let sheet = output.add_worksheet();
        if sheet.set_name(&name).is_err() {
            let safe_name = loop {
                renamed += 1;
                let candidate = format!("恢复表{renamed}");
                if !reserved.contains(&candidate.to_uppercase()) {
                    break candidate;
                }
            };
            sheet.set_name(&safe_name)?;
            notices.push(format!(
                "工作表「{name}」名称无效，静态副本使用「{safe_name}」"
            ));
        }
        match metadata.visible {
            SheetVisible::Visible if !active => {
                sheet.set_active(true);
                active = true;
            }
            SheetVisible::Hidden => {
                sheet.set_hidden(true);
            }
            SheetVisible::VeryHidden => {
                sheet.set_very_hidden(true);
            }
            _ => {}
        };
        count += 1;
        let mut cell_patches = BTreeMap::new();
        if let Some((start_row, start_col)) = cells.start() {
            for (row, col, value) in cells.used_cells() {
                let (row, col) = crate::absolute(start_row, start_col, row, col);
                let col = u16::try_from(col)?;
                let address = row_col_to_cell(row, col);
                let result = match value {
                    Data::Int(value) => sheet.write_number(row, col, *value as f64),
                    Data::Float(value) if value.is_finite() => sheet.write_number(row, col, *value),
                    Data::DateTime(value) if value.as_f64().is_finite() => {
                        let format = if value.is_duration() {
                            &duration
                        } else {
                            &date
                        };
                        sheet.write_number_with_format(row, col, value.as_f64(), format)
                    }
                    Data::Bool(value) => sheet.write_boolean(row, col, *value),
                    Data::String(value) if !value.is_empty() => sheet.write_string(row, col, value),
                    Data::String(_) | Data::Error(_) => {
                        let result = sheet.write_number(row, col, 0);
                        if result.is_ok() {
                            let patch = match value {
                                Data::Error(error) => CellPatch::Error(package::error_token(error)),
                                _ => CellPatch::EmptyString,
                            };
                            cell_patches.insert(address.clone(), patch);
                        }
                        result
                    }
                    Data::Empty => continue,
                    _ => {
                        notices.push(format!("{name}!{address} 的值无法可靠恢复，已留空"));
                        continue;
                    }
                };
                if result.is_err() {
                    notices.push(format!("{name}!{address} 的值超出写入器限制，已留空"));
                }
            }
        }
        if !cell_patches.is_empty() {
            patches.insert(format!("xl/worksheets/sheet{count}.xml"), cell_patches);
        }
    }
    ensure!(count > 0, "保真转换失败，且没有可读取的工作表：{reason:#}");
    if !active {
        let mut title = "转换说明".to_owned();
        let mut suffix = 1;
        while reserved.contains(&title.to_uppercase()) {
            suffix += 1;
            title = format!("转换说明{suffix}");
        }
        let sheet = output.add_worksheet().set_name(&title)?;
        sheet.set_active(true);
        sheet.write_string(
            0,
            0,
            "静态恢复副本。恢复的源工作表均为隐藏状态，详细情况见转换日志。",
        )?;
    }
    let bytes = package::patch(
        &output.save_to_buffer()?,
        patches,
        &[],
        &[],
        &Default::default(),
        &[],
        macro_enabled,
        None,
        &Default::default(),
        &Vec::new(),
        None,
        input.has_1904_epoch(),
        &Default::default(),
        Default::default(),
        &mut notices,
    )?;
    Ok((bytes, notices))
}
