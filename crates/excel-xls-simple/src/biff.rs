use super::biff_links::{
    read_extended_xtis, write_private_xtis, ExternalCacheReference, ExternalLink, LinkRecords,
    ReferenceLabels,
};
use super::biff_names::{DefinedName, Names, IFERROR_INDEX};
use super::charts::{ChartStreams, Charts};
use super::formula_groups::{self, Group, GroupKind};
use super::layout::Layout;
use super::pictures::{self, MediaStore, Pictures};
use super::protection::WorkbookProtection;
use super::shared_rich_strings::SharedRichStrings;
use super::style::StyleRecords;
use super::vba;
use anyhow::{bail, ensure, Context, Result};
use rust_xlsxwriter::Format;
use std::collections::{BTreeMap, BTreeSet};
use std::io::{Cursor, Read, Seek, SeekFrom, Write};
use std::ops::ControlFlow;

pub type Position = (u32, u32);

#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub enum CalcMode {
    #[default]
    Automatic,
    Manual,
    AutomaticExceptTables,
}

fn parse_calc_mode(data: &[u8]) -> Result<CalcMode> {
    ensure!(data.len() == 2, "invalid BIFF CalcMode record length");
    match word(data) {
        0 => Ok(CalcMode::Manual),
        1 => Ok(CalcMode::Automatic),
        2 => Ok(CalcMode::AutomaticExceptTables),
        value => bail!("unsupported BIFF CalcMode value {value}"),
    }
}

pub struct Sheet {
    pub name: String,
    pub formulas: FormulaInventory,
    pub visibility: u8,
    pub vba_module_tab: bool,
    pub layout: Layout,
}

#[derive(Default)]
pub struct FormulaInventory {
    pub all: BTreeSet<Position>,
    pub omitted: BTreeSet<Position>,
    pub(super) groups: BTreeMap<Position, Group>,
    pub needs_recalculation: bool,
    pub external_area_references: BTreeMap<Position, BTreeSet<String>>,
    pub external_cache_references: Vec<(usize, ExternalCacheReference)>,
}

pub struct Prepared {
    pub pictures: MediaStore,
    pub(super) pivots: crate::pivot_cache::PivotParts,
    pub note_fonts: BTreeMap<u16, Format>,
    pub protection: WorkbookProtection,
    pub macro_enabled: bool,
    pub vba_project: Option<Vec<u8>>,
    pub vba_name: Option<String>,
    pub view: Option<WorkbookView>,
    pub calculation_mode: CalcMode,
    pub sheets: Vec<Sheet>,
    pub decoding_copy: Option<Vec<u8>>,
    pub names: Vec<DefinedName>,
    pub function_groups: Vec<String>,
    pub links: Vec<ExternalLink>,
    pub formats: BTreeMap<u16, Format>,
    pub(super) style_xml: crate::style_ext::OOXMLStyles,
    pub notices: BTreeSet<&'static str>,
    pub omitted: Vec<String>,
}

#[derive(Clone, Copy)]
pub struct WorkbookView {
    pub active: usize,
    pub first_tab: usize,
    pub selected_count: usize,
    pub ordinal: usize,
    hidden: bool,
}

fn has_vba_marker<F: Read + Seek>(container: &cfb::CompoundFile<F>) -> bool {
    container.walk().any(|entry| {
        matches!(
            entry.name().to_ascii_uppercase().as_str(),
            "VBA" | "_VBA_PROJECT_CUR" | "_VBA_PROJECT"
        )
    })
}

fn has_document_signature<F: Read + Seek>(container: &cfb::CompoundFile<F>) -> bool {
    ["/_signatures", "/_xmlsignatures"]
        .into_iter()
        .any(|name| container.is_stream(name) || container.is_storage(name))
}

pub fn output_extension<F: Read + Seek>(
    container: &mut cfb::CompoundFile<F>,
) -> Result<&'static str> {
    let vba_marker = has_vba_marker(container);
    let mut stream = container
        .open_stream("/Workbook")
        .context("UNSUPPORTED: expected a BIFF8 Workbook stream")?;
    let mut header = [0u8; 4];
    stream
        .read_exact(&mut header)
        .context("truncated BIFF BOF header")?;
    let size = word(&header[2..]);
    ensure!(size >= 4, "truncated BIFF BOF body");
    let mut prefix = [0u8; 4];
    stream
        .read_exact(&mut prefix)
        .context("truncated BIFF BOF body")?;
    validate_bof(word(&header), &prefix, 0x0005)?;
    stream.seek(SeekFrom::Current(i64::from(size - 4)))?;

    let mut has_project = false;
    let mut has_vba_module_tab = false;
    let mut saw_sheet = false;
    loop {
        stream
            .read_exact(&mut header)
            .context("truncated BIFF workbook globals")?;
        let mut size = word(&header[2..]);
        match word(&header) {
            0x000a => {
                ensure!(size == 0, "invalid BIFF workbook EOF");
                break;
            }
            0x002f => bail!("UNSUPPORTED: encrypted XLS"),
            0x00d3 => has_project = true,
            0x0085 => {
                ensure!(size >= 8, "truncated BoundSheet8");
                let mut prefix = [0; 6];
                stream
                    .read_exact(&mut prefix)
                    .context("truncated BoundSheet8")?;
                has_vba_module_tab |= prefix[5] == 6;
                size -= 6;
                saw_sheet = true;
            }
            _ => {}
        }
        stream.seek(SeekFrom::Current(i64::from(size)))?;
    }
    ensure!(saw_sheet, "XLS contains no worksheets");
    Ok(if has_project || vba_marker || has_vba_module_tab {
        "xlsm"
    } else {
        "xlsx"
    })
}

pub fn has_workbook_header<F: Read + Seek>(container: &mut cfb::CompoundFile<F>) -> bool {
    let Ok(mut workbook) = container.open_stream("/Workbook") else {
        return false;
    };
    let mut header = [0; 8];
    workbook.read_exact(&mut header).is_ok()
        && word(&header[2..]) >= 4
        && workbook.len() >= 4 + u64::from(word(&header[2..]))
        && validate_bof(word(&header), &header[4..], 0x0005).is_ok()
}

pub fn prepare(
    xls: &[u8],
    extended: bool,
    mut resolve_link: impl FnMut(&ExternalLink) -> Result<String>,
) -> Result<Prepared> {
    prepare_inner(xls, extended, None, false, &mut resolve_link)
}

pub(super) fn prepare_formula_validation(
    xls: &[u8],
    mut resolve_link: impl FnMut(&ExternalLink) -> Result<String>,
) -> Result<Prepared> {
    prepare_inner(xls, true, None, true, &mut resolve_link)
}

pub(super) fn read_comment_texts(xls: &[u8]) -> Result<BTreeMap<String, BTreeMap<String, String>>> {
    let mut container = cfb::CompoundFile::open(Cursor::new(xls))?;
    let mut workbook = Vec::new();
    container
        .open_stream("/Workbook")?
        .read_to_end(&mut workbook)?;
    let mut notes = BTreeMap::new();
    for (name, mut sheet) in worksheet_substreams(&workbook)? {
        check_bof(&mut sheet, 0x0010)?;
        let mut records = Vec::new();
        visit_worksheet_records(sheet, |kind, data| {
            records.push((kind, data));
            ControlFlow::<()>::Continue(())
        })?;
        let texts = crate::notes::Notes::cell_texts_from_biff(&records)
            .with_context(|| format!("无法核验源 XLS 的批注：{name}"))?;
        ensure!(
            notes.insert(name, texts).is_none(),
            "duplicate BIFF worksheet"
        );
    }
    Ok(notes)
}

pub(super) fn read_tables(xls: &[u8]) -> Result<Vec<(String, Vec<crate::tables::SheetTable>)>> {
    let mut container = cfb::CompoundFile::open(Cursor::new(xls))?;
    let mut workbook = Vec::new();
    container
        .open_stream("/Workbook")?
        .read_to_end(&mut workbook)?;
    let mut inventory = Vec::new();
    for (name, mut sheet) in worksheet_substreams(&workbook)? {
        check_bof(&mut sheet, 0x0010)?;
        let mut records = Vec::new();
        visit_worksheet_records(sheet, |kind, data| {
            records.push((kind, data));
            ControlFlow::<()>::Continue(())
        })?;
        let count = records
            .iter()
            .filter(|(kind, data)| {
                matches!(kind, 0x0872 | 0x0878) && data.len() >= 14 && word(&data[12..]) == 5
            })
            .count();
        if count == 0 {
            continue;
        }
        let mut error = None;
        let tables = crate::tables::SheetTable::read_all(&records, |_, problem| {
            error.get_or_insert(problem);
        });
        if let Some(error) = error {
            return Err(error).with_context(|| format!("工作表「{name}」的 Excel 表格无法迁移"));
        }
        ensure!(
            tables.len() == count,
            "无法完整迁移工作表「{name}」的 Excel 表格"
        );
        inventory.push((name, tables));
    }
    Ok(inventory)
}

pub(super) fn find_short_rk_record<F: Read + Seek>(
    container: &mut cfb::CompoundFile<F>,
) -> Result<Option<(String, Option<Position>)>> {
    let mut workbook = Vec::new();
    container
        .open_stream("/Workbook")?
        .read_to_end(&mut workbook)?;
    for (name, mut sheet) in worksheet_substreams(&workbook)? {
        check_bof(&mut sheet, 0x0010)?;
        let found = visit_worksheet_records(sheet, |kind, data| {
            if kind == 0x027e && data.len() < 10 {
                let position =
                    (data.len() >= 4).then(|| (u32::from(word(data)), u32::from(word(&data[2..]))));
                ControlFlow::Break(position)
            } else {
                ControlFlow::Continue(())
            }
        })?;
        if let Some(position) = found {
            return Ok(Some((name, position)));
        }
    }
    Ok(None)
}

fn worksheet_substreams(workbook: &[u8]) -> Result<Vec<(String, &[u8])>> {
    let mut globals = workbook;
    check_bof(&mut globals, 0x0005)?;
    let mut sheets = Vec::new();
    loop {
        let (kind, data) = record(&mut globals)?;
        match kind {
            0x000a => break,
            0x002f => bail!("UNSUPPORTED: encrypted XLS"),
            0x0085 => {
                ensure!(data.len() >= 8, "truncated BoundSheet8");
                if data[5] == 0 {
                    let offset = u32::from_le_bytes(data[..4].try_into()?) as usize;
                    let name = unicode(&data[8..], usize::from(data[6]), data[7])?;
                    let sheet = workbook
                        .get(offset..)
                        .context("invalid BIFF sheet offset")?;
                    sheets.push((name, sheet));
                }
            }
            _ => {}
        }
    }
    Ok(sheets)
}

fn visit_worksheet_records<'a, T>(
    mut sheet: &'a [u8],
    mut visit: impl FnMut(u16, &'a [u8]) -> ControlFlow<T>,
) -> Result<Option<T>> {
    let mut depth = 0u32;
    loop {
        let (kind, data) = record(&mut sheet)?;
        match kind {
            0x0809 => depth += 1,
            0x000a if depth == 0 => return Ok(None),
            0x000a => depth -= 1,
            _ if depth == 0 => {
                if let ControlFlow::Break(value) = visit(kind, data) {
                    return Ok(Some(value));
                }
            }
            _ => {}
        }
    }
}

fn prepare_inner(
    xls: &[u8],
    extended: bool,
    vba_omission: Option<String>,
    formula_validation: bool,
    resolve_link: &mut impl FnMut(&ExternalLink) -> Result<String>,
) -> Result<Prepared> {
    let mut container = cfb::CompoundFile::open(Cursor::new(xls)).context("open XLS container")?;
    let vba_marker = has_vba_marker(&container);
    ensure!(
        extended || !vba_marker,
        "UNSUPPORTED: XLS 含 VBA，纯 Rust 简易转换不能保留宏"
    );
    let mut workbook = Vec::new();
    container
        .open_stream("/Workbook")
        .context("UNSUPPORTED: expected a BIFF8 Workbook stream")?
        .read_to_end(&mut workbook)?;
    let mut globals = workbook.as_slice();
    check_bof(&mut globals, 0x0005)?;
    let globals_start = workbook.len() - globals.len();
    let mut sheets = Vec::new();
    let mut books = Vec::new();
    let mut references = Vec::new();
    let mut names = Vec::new();
    let mut links = LinkRecords::default();
    let mut styles = StyleRecords::default();
    let mut notices = BTreeSet::new();
    let mut omitted = Vec::new();
    if extended && has_document_signature(&container) {
        omitted.push("源工作簿的文档签名未迁移，转换副本需要重新签名".to_owned());
    }
    if extended && container.is_stream("/Ctls") {
        omitted.push("源工作簿的 ActiveX 控件未迁移，相关 VBA 过程可能无法运行".to_owned());
    }
    if extended && container.is_storage("/ObjectPool") {
        omitted.push("源工作簿的嵌入或链接对象存储未迁移，相关对象和交互可能不可用".to_owned());
    }
    let mut global_records = Vec::new();
    let mut replace_short_xf = false;
    let mut protection = WorkbookProtection::default();
    let mut has_project = false;
    let mut invalid_project_marker = false;
    let mut vba_name = None;
    let mut invalid_vba_name = false;
    let mut date_system = None;
    let mut rewrite_date_system = false;
    let mut conflicting_date_system = false;
    let mut view: Option<WorkbookView> = None;
    let mut calculation_mode = CalcMode::Automatic;
    let mut view_count = 0;
    let mut repair_sheet_visibility = false;
    loop {
        let record_offset = workbook.len() - globals.len();
        let (kind, data) = record(&mut globals)?;
        if extended {
            global_records.push((kind, data));
            if let Err(error) = protection.read(kind, data) {
                omitted.push(format!("工作簿保护记录 {kind:#06x} 未迁移：{error:#}"));
            }
        }
        if !extended {
            links
                .read(kind, data, false)
                .context("UNSUPPORTED: external workbook metadata")?;
        }
        if let Err(error) = styles.read(kind, data, &mut notices) {
            if !extended {
                return Err(error).context("read BIFF styles");
            }
            replace_short_xf |= kind == 0x00e0 && data.len() < 4;
            omitted.push(format!("全局样式记录 {kind:#06x} 未迁移：{error:#}"));
        }
        match kind {
            0x000a => {
                ensure!(!extended || data.is_empty(), "invalid BIFF workbook EOF");
                break;
            }
            0x002f => bail!("UNSUPPORTED: encrypted XLS"),
            0x0022 if extended => {
                if data.len() != 2 || word(data) > 1 {
                    rewrite_date_system = true;
                } else if let Some(previous) = date_system {
                    rewrite_date_system = true;
                    conflicting_date_system |= previous != word(data);
                } else {
                    date_system = Some(word(data));
                }
            }
            0x000d => match parse_calc_mode(data) {
                Ok(mode) => calculation_mode = mode,
                Err(_) if extended => {
                    notices
                        .insert("源计算模式记录无效，副本沿用已读取的有效模式或默认自动计算模式");
                }
                Err(error) => return Err(error),
            },
            0x00d3 if !extended => bail!("UNSUPPORTED: XLS 含 VBA，纯 Rust 简易转换不能保留宏"),
            0x00d3 => {
                invalid_project_marker |= has_project || !data.is_empty();
                has_project = true;
            }
            0x01ba if extended => match vba::code_name(data) {
                Ok(name) => invalid_vba_name |= vba_name.replace(name).is_some(),
                Err(_) => invalid_vba_name = true,
            },
            0x003d if extended => {
                let ordinal = view_count;
                view_count += 1;
                if data.len() != 18 {
                    omitted.push(format!(
                        "第 {} 个工作簿窗口视图未迁移：BIFF WINDOW1 长度无效",
                        ordinal + 1
                    ));
                    continue;
                }
                let next = WorkbookView {
                    active: usize::from(word(&data[10..])),
                    first_tab: usize::from(word(&data[12..])),
                    selected_count: usize::from(word(&data[14..])),
                    ordinal,
                    hidden: word(&data[8..]) & 0x0005 != 0,
                };
                if view.is_some() {
                    notices.insert("只迁移一个工作簿窗口视图，优先使用源文件的首个可见视图");
                }
                if view.is_none_or(|previous| previous.hidden && !next.hidden) {
                    view = Some(next);
                }
            }
            0x00eb if !extended => {
                notices.insert("批注、图片、图表或其他绘图对象未迁移");
            }
            0x0085 => {
                ensure!(data.len() >= 8, "truncated BoundSheet8");
                let sheet_type = data[5];
                ensure!(
                    sheet_type == 0 || extended && matches!(sheet_type, 1 | 2 | 6),
                    "UNSUPPORTED: non-worksheet XLS tab (type {sheet_type:#04x})"
                );
                let offset = u32::from_le_bytes(data[..4].try_into()?) as usize;
                let name = unicode(&data[8..], usize::from(data[6]), data[7])?;
                let mut visibility = data[4] & 3;
                if visibility == 3 {
                    ensure!(extended, "invalid BIFF8 sheet visibility");
                    visibility = 2;
                    omitted.push(format!(
                        "工作表「{name}」的可见性标记无效，副本以深度隐藏保留该表"
                    ));
                }
                repair_sheet_visibility |= extended && visibility != data[4];
                sheets.push((name, offset, record_offset + 4, visibility, sheet_type));
            }
            0x01ae => books.push(data.len() == 4 && word(&data[2..]) == 0x0401),
            0x0018 => names.push(data),
            0x0017 if !extended => {
                let header = data.get(..2).context("truncated ExternSheet")?;
                let count = usize::from(word(header));
                ensure!(
                    data.len() == 2 + count * 6,
                    "UNSUPPORTED: split ExternSheet record"
                );
                references.extend(
                    data[2..]
                        .chunks_exact(6)
                        .map(|entry| (word(entry), word(&entry[2..]), word(&entry[4..]))),
                );
            }
            _ => {}
        }
    }
    let date_system_label = if date_system == Some(1) {
        "1904"
    } else {
        "1900"
    };
    if conflicting_date_system {
        omitted.push(format!(
            "源文件日期系统记录冲突，副本采用首个有效的 {date_system_label} 日期系统；原始日期序列值已保留，请核对日期显示"
        ));
    } else if rewrite_date_system {
        omitted.push(if date_system.is_some() {
            format!("已略过重复或无效的日期系统记录，副本采用 {date_system_label} 日期系统")
        } else {
            "无法确认源文件的日期系统，副本采用默认 1900 日期系统；原始日期序列值已保留，请核对日期显示".to_owned()
        });
    }
    let mut rewrite_xtis = false;
    if extended {
        (references, rewrite_xtis) = read_extended_xtis(&global_records, &mut omitted);
        links.read_extended_globals(&global_records, &mut *resolve_link, &mut omitted);
        protection.repair_optional(|notice| omitted.push(notice));
    }
    ensure!(!sheets.is_empty(), "XLS contains no worksheets");
    let macro_enabled = has_project || vba_marker || sheets.iter().any(|sheet| sheet.4 == 6);
    let vba_project = if let Some(reason) = vba_omission {
        omitted.push(reason);
        None
    } else if macro_enabled {
        let copied = (|| {
            ensure!(
                has_project && !invalid_project_marker && container.is_storage(vba::XLS_STORAGE),
                "BIFF ObProj 标记无效或与 VBA 项目存储不一致"
            );
            ensure!(
                !invalid_vba_name && vba_name.as_ref().is_some_and(|name| !name.is_empty()),
                "工作簿 VBA CodeName 缺失、无效或重复"
            );
            vba::copy_project(&mut container).context("读取 BIFF8 VBA 项目")
        })();
        if copied.is_ok() {
            match vba::has_signature_property(&mut container) {
                Ok(true) => {
                    omitted.push("源 VBA 项目签名未迁移，副本中的宏需要重新签名".to_owned())
                }
                Ok(false) => (),
                Err(error) => omitted.push(format!(
                    "无法确认源 VBA 签名状态，签名元数据未迁移：{error:#}"
                )),
            }
        }
        match copied {
            Ok(project) => Some(project),
            Err(error) => {
                omitted.push(format!("VBA 未迁移，XLSM 副本不含 VBA 项目：{error:#}"));
                None
            }
        }
    } else {
        None
    };
    let tabs: Vec<_> = sheets.iter().map(|(title, ..)| title.as_str()).collect();
    let mut link_labels = ReferenceLabels::new(names.len())?;
    let function_groups = if vba_project.is_some() {
        crate::biff_names::recover_function_groups(&global_records, &mut omitted)
    } else {
        Default::default()
    };
    let groups = vba_project.as_ref().map(|_| &function_groups);
    let future_functions = if formula_validation {
        names.iter().enumerate().filter_map(|(index, record)| {
            crate::biff_names::validation_future_function(record).map(|name| (index, name))
        }).collect::<BTreeMap<_, _>>()
    } else {
        BTreeMap::new()
    };
    let mut names = if extended {
        Names::read_with_report(
            &names,
            &tabs,
            &books,
            &references,
            groups,
            Some(&mut |index, error| {
                omitted.push(format!(
                    "第 {} 个 BIFF 定义名称未迁移：{error:#}",
                    index + 1
                ));
            }),
        )?
    } else {
        Names::read(&names, &tabs, &books, &references, groups)?
    };
    if extended {
        if let Err(error) = names.read_comments(&global_records) {
            omitted.push(format!("部分 BIFF 定义名称的注释未迁移：{error:#}"));
        }
    }
    let function_groups = function_groups.labels;
    let globals_end = workbook.len() - globals.len();
    let shared_rich_strings =
        SharedRichStrings::read(&global_records, extended.then_some(&styles), &mut omitted);
    let mut inventory = Vec::with_capacity(sheets.len());
    let mut substreams = Vec::with_capacity(sheets.len());
    let sheet_starts: BTreeSet<_> = sheets.iter().map(|(_, start, ..)| *start).collect();
    ensure!(
        !extended || sheet_starts.len() == sheets.len(),
        "duplicate BIFF sheet offsets"
    );
    let rebuild_globals =
        names.has_omitted() || replace_short_xf || rewrite_xtis || rewrite_date_system;
    let mut changed = rebuild_globals || repair_sheet_visibility;
    for (tab, (name, start, bound_sheet_offset, visibility, sheet_type)) in
        sheets.iter().enumerate()
    {
        ensure!(*start >= globals_end, "invalid sheet offset");
        let end = if extended {
            sheet_starts
                .range((
                    std::ops::Bound::Excluded(*start),
                    std::ops::Bound::Unbounded,
                ))
                .next()
                .copied()
                .unwrap_or(workbook.len())
        } else {
            workbook.len()
        };
        let source = workbook.get(*start..end).context("invalid sheet offsets")?;
        let mut context = FormulaContext {
            tab,
            extended,
            static_macro_sheet: *sheet_type == 1,
            sheet_names: &tabs,
            books: &books,
            refs: &references,
            names: &names,
            future_functions: &future_functions,
            links: &links,
            link_labels: &mut link_labels,
        };
        let (formulas, length, expanded, mut layout) = match *sheet_type {
            2 => prepare_chart_sheet(source, name, &context, &mut omitted).or_else(|error| {
                omitted.push(format!(
                    "图表工作表「{name}」的 BIFF 子流无法读取，保留同名空白工作表：{error:#}"
                ));
                Ok((
                    FormulaInventory::default(),
                    source.len(),
                    Some(blank_decoding_sheet()?),
                    Layout::default(),
                ))
            }),
            6 => {
                omitted.push(format!(
                    "VBA 模块标签「{name}」保留为同名空白工作表；仅从可验证的 VBA 项目存储迁移代码"
                ));
                Ok((
                    FormulaInventory::default(),
                    source.len(),
                    Some(blank_decoding_sheet()?),
                    Layout::default(),
                ))
            }
            _ => prepare_sheet(
                source,
                name,
                &mut context,
                &styles,
                &shared_rich_strings,
                &mut notices,
                &mut omitted,
            ),
        }
        .with_context(|| format!("worksheet {name}"))?;
        if extended {
            layout.protection.repair_optional(&protection, |notice| {
                omitted.push(format!("工作表「{name}」：{notice}"));
            });
        }
        changed |= expanded.is_some();
        substreams.push((
            *bound_sheet_offset,
            &source[..length],
            expanded,
            *sheet_type,
        ));
        inventory.push(Sheet {
            name: name.clone(),
            formulas,
            visibility: *visibility,
            vba_module_tab: *sheet_type == 6,
            layout,
        });
    }
    if let Some(workbook_code_name) = vba_name.as_deref().filter(|_| vba_project.is_some()) {
        if let Err(error) = vba::verify_document_modules(
            &mut container,
            std::iter::once(workbook_code_name).chain(
                inventory
                    .iter()
                    .filter(|sheet| {
                        !sheet.vba_module_tab
                            && (!sheet.layout.static_macro_sheet || sheet.layout.vba_name.is_some())
                    })
                    .map(|sheet| sheet.layout.vba_name.as_deref().unwrap_or("")),
            ),
        ) {
            // Rebuild with VBA handling disabled so defined names and objects
            // do not retain macro bindings to an omitted project.
            return prepare_inner(
                xls,
                extended,
                Some(format!("VBA 未迁移，XLSM 副本不含 VBA 项目：{error:#}")),
                formula_validation,
                resolve_link,
            );
        }
    }
    let mut used_formats = BTreeSet::from([0]);
    for sheet in &inventory {
        sheet.layout.used_formats(&mut used_formats);
    }
    let (formats, style_xml) =
        styles.formats(&used_formats, &mut notices, extended, &mut omitted)?;
    let pivots = if extended {
        crate::pivot_cache::build_parts(
            &mut container,
            &global_records,
            &tabs,
            &names,
            &inventory,
            &mut omitted,
        )
    } else {
        Default::default()
    };
    let pictures = if inventory
        .iter()
        .any(|sheet| sheet.layout.pictures.has_images())
    {
        let media = match pictures::read_store(&global_records) {
            Ok(media) => media,
            Err(error) => {
                omitted.push(format!("OfficeArt 图片库无法读取：{error:#}"));
                MediaStore::new()
            }
        };
        for sheet in &mut inventory {
            sheet
                .layout
                .pictures
                .retain_available_media(&media, |record, reason| {
                    omitted.push(format!(
                        "工作表「{}」的图片（BIFF 记录 {record}）未迁移：{reason}",
                        sheet.name
                    ));
                });
        }
        if inventory
            .iter()
            .any(|sheet| sheet.layout.pictures.has_images())
        {
            notices
                .insert("图片已搬运原始媒体和单元格锚点；横向偏移按 96 DPI、数字宽度 8 像素换算");
        }
        media
    } else {
        MediaStore::new()
    };
    for sheet in &mut inventory {
        sheet.layout.notes.prepare_rich_text(&styles, |notice| {
            omitted.push(format!("工作表「{}」：{notice}", sheet.name));
        });
    }
    let note_fonts = inventory
        .iter()
        .flat_map(|sheet| sheet.layout.notes.fonts())
        .collect::<BTreeSet<_>>()
        .into_iter()
        .map(|index| {
            let format = styles.indexed_font(index).unwrap_or_else(|error| {
                omitted.push(format!(
                    "批注字体索引 {index} 无法读取，使用默认字体并保留文字：{error:#}"
                ));
                Format::new()
            });
            (index, format.set_background_color("#FFFFE1"))
        })
        .collect::<BTreeMap<_, _>>();
    let external_cache_references_are_complete = extended
        && !macro_enabled
        && names.is_empty()
        && pivots.is_empty()
        && omitted.is_empty()
        && inventory.iter().all(|sheet| {
            sheet.formulas.omitted.is_empty()
                && sheet.layout.charts.is_empty()
                && sheet.layout.validations.is_empty()
                && sheet.layout.conditional_formats.is_empty()
                && sheet.layout.tables.is_empty()
        });
    if external_cache_references_are_complete {
        let mut references = vec![Vec::new(); links.links.len()];
        for (link, reference) in inventory
            .iter()
            .flat_map(|sheet| &sheet.formulas.external_cache_references)
        {
            if let Some(ranges) = references.get_mut(*link) {
                ranges.push(reference.clone());
            }
        }
        for (index, link) in links.links.iter_mut().enumerate() {
            if link.names.iter().all(Option::is_none) {
                link.cache_references_complete = true;
                link.referenced_cache_ranges = std::mem::take(&mut references[index]);
            }
        }
    }
    if !changed {
        return Ok(Prepared {
            pictures,
            pivots,
            note_fonts,
            protection,
            macro_enabled,
            vba_project,
            vba_name,
            view,
            calculation_mode,
            sheets: inventory,
            decoding_copy: None,
            names: names.into_definitions(),
            function_groups,
            links: links.links,
            formats,
            style_xml,
            notices,
            omitted,
        });
    }

    // This stream is solely an in-memory Calamine input. Calamine scans the
    // BIFF sheet records in order, without consulting BIFF INDEX/DBCell offsets.
    ensure!(
        workbook[globals_end - 4..globals_end] == [0x0a, 0, 0, 0],
        "invalid global BIFF EOF"
    );
    let mut sheet_offsets = BTreeMap::new();
    let mut normalised = if rebuild_globals {
        let mut stream = workbook[..globals_start].to_vec();
        let mut cursor = globals_start;
        let mut name_index = 0;
        let mut in_xti = false;
        let mut date_system_written = false;
        for &(kind, data) in &global_records {
            if kind == 0x000a {
                break;
            }
            if kind == 0x0085 {
                sheet_offsets.insert(cursor + 4, stream.len() + 4);
            }
            cursor += 4 + data.len();
            in_xti = kind == 0x0017 || in_xti && kind == 0x003c;
            if rewrite_xtis && in_xti {
                continue;
            }
            if rewrite_date_system && kind == 0x0022 {
                if !date_system_written {
                    write_record(&mut stream, kind, &date_system.unwrap_or(0).to_le_bytes())?;
                    date_system_written = true;
                }
                continue;
            }
            let mut payload = data;
            let mut placeholder = [0; 16];
            if kind == 0x00e0 && data.len() < 4 {
                // Preserve the XF ordinal for Calamine's number format lookup.
                payload = &[0; 20];
            }
            if kind == 0x0018 {
                if names.omitted(name_index) && !future_functions.contains_key(&name_index) {
                    // Preserve the private reader's original name indices without
                    // passing it the malformed name body. Never export this name.
                    placeholder[3] = 1;
                    placeholder[15] = b'_';
                    payload = &placeholder;
                }
                name_index += 1;
            }
            write_record(&mut stream, kind, payload)?;
        }
        if rewrite_xtis {
            write_private_xtis(&mut stream, &references)?;
        }
        stream
    } else {
        workbook[..globals_end - 4].to_vec()
    };
    link_labels.write(&mut normalised)?;
    normalised.extend_from_slice(&workbook[globals_end - 4..globals_end]);
    for ((original_offset, original, expanded, sheet_type), sheet) in
        substreams.into_iter().zip(&inventory)
    {
        let start = u32::try_from(normalised.len())?;
        let offset = if rebuild_globals {
            *sheet_offsets
                .get(&original_offset)
                .context("missing rebuilt BoundSheet offset")?
        } else {
            original_offset
        };
        normalised[offset..offset + 4].copy_from_slice(&start.to_le_bytes());
        if repair_sheet_visibility {
            normalised[offset + 4] = sheet.visibility;
        }
        if matches!(sheet_type, 1 | 2 | 6) {
            normalised[offset + 5] = 0;
        }
        normalised.extend_from_slice(expanded.as_deref().unwrap_or(original));
    }
    let mut decoding_input =
        cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))?;
    decoding_input
        .create_stream("/Workbook")?
        .write_all(&normalised)?;
    decoding_input.flush()?;
    Ok(Prepared {
        pictures,
        pivots,
        note_fonts,
        protection,
        macro_enabled,
        vba_project,
        vba_name,
        view,
        calculation_mode,
        sheets: inventory,
        decoding_copy: Some(decoding_input.into_inner().into_inner()),
        names: names.into_definitions(),
        function_groups,
        links: links.links,
        formats,
        style_xml,
        notices,
        omitted,
    })
}

struct SharedFormula<'a> {
    first: Position,
    last: Position,
    anchor_record: usize,
    expected: u8,
    seen: usize,
    tokens: &'a [u8],
}

impl<'a> SharedFormula<'a> {
    fn read(body: &'a [u8], anchor_record: usize, anchor: Position) -> Result<Self> {
        ensure!(body.len() >= 10, "truncated ShrFmla header");
        let first = (u32::from(word(body)), u32::from(body[4]));
        let last = (u32::from(word(&body[2..])), u32::from(body[5]));
        let expected = body[7];
        let tokens = formula_tokens(body, 8)?;
        let group = Self {
            first,
            last,
            anchor_record,
            expected,
            seen: 0,
            tokens,
        };
        ensure!(group.contains(anchor), "invalid ShrFmla range");
        Ok(group)
    }

    fn contains(&self, (row, col): Position) -> bool {
        (self.first.0..=self.last.0).contains(&row) && (self.first.1..=self.last.1).contains(&col)
    }
}

fn blank_decoding_sheet() -> Result<Vec<u8>> {
    let mut sheet = Vec::new();
    let mut bof = [0; 16];
    bof[..4].copy_from_slice(&[0, 6, 0x10, 0]);
    write_record(&mut sheet, 0x0809, &bof)?;
    write_record(&mut sheet, 0x000a, &[])?;
    Ok(sheet)
}

fn prepare_chart_sheet(
    source: &[u8],
    name: &str,
    workbook: &FormulaContext<'_>,
    omitted: &mut Vec<String>,
) -> Result<(FormulaInventory, usize, Option<Vec<u8>>, Layout)> {
    let mut remaining = source;
    check_bof(&mut remaining, 0x0020)?;
    let mut records = Vec::new();
    let mut depth = 0usize;
    let mut nested = false;
    let mut layout = Layout::default();
    loop {
        let (kind, data) = record(&mut remaining).context("read chart sheet through its EOF")?;
        match kind {
            0x0809 => {
                depth += 1;
                nested = true;
            }
            0x000a if depth == 0 => {
                ensure!(data.is_empty(), "invalid BIFF chart sheet EOF");
                break;
            }
            0x000a => depth -= 1,
            0x01ba if depth == 0 => {
                layout.vba_name = optional_sheet_feature(
                    vba::code_name(data).map(Some),
                    name,
                    "图表工作表代码名",
                    omitted,
                );
            }
            _ if depth == 0 => records.push((kind, data)),
            _ => {}
        }
    }
    let charts = if nested {
        Err(anyhow::anyhow!("图表工作表含嵌套子流"))
    } else {
        Charts::from_chart_sheet(&records, |index| workbook.local_reference_sheet(index))
    };
    match charts {
        Ok(charts) => {
            if charts.has_omitted_pie_point_styles() {
                omitted.push(format!("图表工作表「{name}」的饼图数据点个别格式未迁移"));
            }
            layout.charts = charts;
            omitted.push(format!(
                "图表工作表「{name}」已转为同名普通工作表，独立图表页版式未迁移"
            ));
        }
        Err(error) => omitted.push(format!(
            "图表工作表「{name}」的图表未迁移，保留同名空白工作表：{error:#}"
        )),
    }
    // Do not expose chart cache records as ordinary cell data to Calamine.
    Ok((
        FormulaInventory::default(),
        source.len() - remaining.len(),
        Some(blank_decoding_sheet()?),
        layout,
    ))
}

fn prepare_sheet(
    source: &[u8],
    name: &str,
    workbook: &mut FormulaContext<'_>,
    styles: &StyleRecords<'_>,
    shared_rich_strings: &SharedRichStrings,
    notices: &mut BTreeSet<&'static str>,
    omitted: &mut Vec<String>,
) -> Result<(FormulaInventory, usize, Option<Vec<u8>>, Layout)> {
    let extended = workbook.extended;
    let mut remaining = source;
    let static_macro_sheet = workbook.static_macro_sheet;
    check_bof(
        &mut remaining,
        if static_macro_sheet { 0x0040 } else { 0x0010 },
    )?;
    let bof_length = source.len() - remaining.len();
    if static_macro_sheet {
        omitted.push(format!(
            "Excel 4.0 宏工作表「{name}」已转为同名静态工作表；保留可读取的值和原缓存，宏命令未迁移"
        ));
    }
    let mut records = Vec::new();
    let mut groups = BTreeMap::new();
    let mut ambiguous_shared_anchors = BTreeSet::new();
    let mut charts = ChartStreams::new();
    let mut stripped_substream = false;
    let mut tail_error = None;
    'sheet: loop {
        let current = match record(&mut remaining) {
            Ok(current) => current,
            Err(error) if extended => {
                tail_error = Some(error);
                break;
            }
            Err(error) => return Err(error),
        };
        if extended && current.0 == 0x000a && !current.1.is_empty() {
            tail_error = Some(anyhow::anyhow!("结束记录长度无效"));
            break;
        }
        if extended && current.0 == 0x0809 {
            stripped_substream = true;
            let owner = records
                .last()
                .is_some_and(|&(kind, data): &(u16, &[u8])| {
                    kind == 0x005d && data.get(4..6) == Some(&[5, 0])
                })
                .then(|| records.len() - 1);
            let supported = current.1.starts_with(&[0, 6, 0x20, 0]);
            let mut children = Vec::new();
            let mut depth = 0;
            let mut nested = false;
            let valid_end;
            loop {
                let (kind, data) = match record(&mut remaining) {
                    Ok(record) => record,
                    Err(error) => {
                        tail_error = Some(error.context("嵌入绘图子流不完整"));
                        break 'sheet;
                    }
                };
                match kind {
                    0x0809 => {
                        depth += 1;
                        nested = true;
                    }
                    0x000a if depth == 0 => {
                        valid_end = data.is_empty();
                        break;
                    }
                    0x000a => depth -= 1,
                    _ if depth == 0 && supported && owner.is_some() => children.push((kind, data)),
                    _ => {}
                }
            }
            let reason = match owner {
                None => "缺少对应的图表对象记录",
                Some(_) if !supported => "子流不是 BIFF8 嵌入图表",
                Some(_) if nested => "含无法迁移的嵌套子流",
                Some(_) if !valid_end => "子流结束记录无效",
                Some(owner) => {
                    if let std::collections::btree_map::Entry::Vacant(entry) = charts.entry(owner) {
                        entry.insert(children);
                        continue;
                    }
                    "与前一个图表子流重复绑定同一对象"
                }
            };
            omitted.push(format!(
                "工作表「{name}」在 BIFF 记录 {} 后的绘图子流未迁移：{reason}",
                records.len()
            ));
            continue;
        }
        match current.0 {
            0x005d if extended => optional_sheet_feature(
                vba::check_sheet_object(current.1),
                name,
                &format!("控件或对象绑定（BIFF 记录 {}）", records.len()),
                omitted,
            ),
            0x04bc if static_macro_sheet => (),
            0x04bc => {
                let group = (|| {
                    let &(kind, body) =
                        records.last().context("ShrFmla has no preceding Formula")?;
                    ensure!(kind == 0x0006, "ShrFmla has no preceding Formula");
                    let (position, flags, tokens) = formula_record(body)?;
                    ensure!(
                        flags & 8 != 0 && shared_anchor(tokens)? == position,
                        "ShrFmla anchor is not a self-referencing shared Formula"
                    );
                    let group = SharedFormula::read(current.1, records.len() - 1, position)?;
                    if ambiguous_shared_anchors.contains(&position)
                        || groups.contains_key(&position)
                    {
                        groups.remove(&position);
                        ambiguous_shared_anchors.insert(position);
                        bail!("duplicate ShrFmla anchor");
                    }
                    groups.insert(position, group);
                    Ok(())
                })();
                if extended {
                    optional_sheet_feature(group, name, "无法解析的共享公式定义", omitted);
                } else {
                    group.with_context(|| {
                        format!("UNSUPPORTED: {name}: incomplete shared formula")
                    })?;
                }
            }
            0x0221 | 0x0236 if extended => (),
            0x0221 | 0x0236 => bail!("UNSUPPORTED: {name}: array or data-table formula"),
            _ => {}
        }
        records.push(current);
        if current.0 == 0x000a {
            break;
        }
    }
    let repaired_eof = tail_error.is_some();
    if let Some(error) = tail_error {
        omitted.push(format!(
            "工作表「{name}」的 BIFF 尾部未迁移，已保留之前的完整记录：{error:#}"
        ));
        records.push((0x000a, &[]));
    }
    // Calamine receives only worksheet-level records, ending with a valid EOF.
    let has_group_records = extended
        && records
            .iter()
            .any(|(kind, _)| matches!(kind, 0x0221 | 0x0236));
    let definitions = if has_group_records && !static_macro_sheet {
        formula_groups::read_definitions(&records, name, omitted)
    } else {
        BTreeMap::new()
    };
    let mut rewrite_sheet = static_macro_sheet
        || has_group_records
        || stripped_substream
        || repaired_eof
        || !groups.is_empty()
        || workbook.names.has_future_iferror()
        || !workbook.links.links.is_empty();
    let mut expanded = (rewrite_sheet
        || extended
            && records.iter().any(|&(kind, data)| {
                matches!(kind, 0x0006 | 0x0207)
                    || kind == 0x00e5 && !valid_merge_record(data)
                    || kind == 0x0200 && !valid_dimensions_record(data)
                    || invalid_cell_record(kind, data, shared_rich_strings)
                    || damaged_multiple_cells(kind, data)
            }))
    .then(|| {
        let mut bof = source[..bof_length].to_vec();
        if static_macro_sheet {
            bof[6..8].copy_from_slice(&0x0010u16.to_le_bytes());
        }
        bof
    });
    let mut formulas = FormulaInventory::default();
    let mut expects_string: Option<Position> = None;
    let mut discard_string_continuations = false;
    let mut custom_view = false;
    let mut saw_tab_color = false;
    let mut layout = Layout::default();
    layout.static_macro_sheet = static_macro_sheet;
    let mut invalid_code_name = false;
    if extended {
        layout.conditional_formats =
            crate::conditional::ConditionalFormats::read(&records, workbook.tab, styles, |error| {
                omitted.push(format!("工作表「{name}」的条件格式未迁移：{error:#}"));
            });
        layout.notes = optional_sheet_feature(
            crate::notes::Notes::read(&records, notices, |message| {
                omitted.push(format!("工作表「{name}」：{message}"));
            }),
            name,
            "批注",
            omitted,
        );
        layout.pictures = optional_sheet_feature(
            Pictures::read_with_report(
                &records,
                workbook.names,
                workbook.tab,
                styles,
                |index| workbook.local_reference_sheet(index),
                Some(&mut |ordinal, error| {
                    let label = if ordinal == 0 {
                        "绘图对象".to_owned()
                    } else {
                        format!("第 {ordinal} 个绘图对象")
                    };
                    omitted.push(format!("工作表「{name}」的{label}未迁移：{error:#}"));
                }),
            ),
            name,
            "图片及形状",
            omitted,
        );
        for (object, flags) in layout.pictures.omitted_picture_display_flags() {
            omitted.push(format!(
                "工作表「{name}」保留了嵌入图片，BIFF 对象记录 {object} 的部分显示或交互属性未迁移（标记 {flags:#04x}）"
            ));
        }
        if layout.pictures.has_shapes() {
            notices.insert("矩形和椭圆保留尺寸、定位、纯色填充和线框；无源名称时生成默认名称");
        }
        if layout.pictures.has_metro_shapes() {
            notices.insert("带文字形状按源 DrawingML 保留锚点和单段文字；已将支持的主题颜色和线型展开为固定格式");
        }
        layout.charts = optional_sheet_feature(
            Charts::read(
                &records,
                charts,
                |index| workbook.local_reference_sheet(index),
                |index, error| {
                    omitted.push(format!(
                        "工作表「{name}」的嵌入图表（BIFF 记录 {index}）未迁移：{error:#}"
                    ));
                },
            ),
            name,
            "嵌入图表",
            omitted,
        );
        if layout.charts.has_omitted_pie_point_styles() {
            omitted.push(format!("工作表「{name}」的饼图数据点个别格式未迁移"));
        }
        layout.pivot_views = optional_sheet_feature(
            crate::pivot_view::read_views(&records, styles, |index, error| {
                omitted.push(format!(
                    "工作表「{name}」的透视表（BIFF 记录 {index}）未迁移：{error:#}"
                ));
            }),
            name,
            "透视表定义",
            omitted,
        );
        if !layout.charts.is_empty() {
            notices.insert(
                "图表已迁移系列引用和文字标题；配色、数据标记、坐标轴样式和精确版式可能不同",
            );
        }
        layout.tables = crate::tables::SheetTable::read_all(&records, |index, error| {
            omitted.push(format!(
                "工作表「{name}」的 Excel 表格（BIFF 记录 {index}）未迁移：{error:#}"
            ));
        });
        let table_filter_active = layout.tables.iter().any(|table| table.filter_active);
        let auto_filter = crate::auto_filter::AutoFilter::read(
            &records,
            workbook.names,
            workbook.tab,
            name,
            table_filter_active,
        )
        .and_then(|filter| {
            if let Some(bounds) = filter.bounds() {
                ensure!(
                    layout.tables.iter().all(|table| !table.overlaps(bounds)),
                    "筛选范围与已迁移的 Excel 表格重叠"
                );
            }
            Ok(filter)
        });
        layout.auto_filter = optional_sheet_feature(auto_filter, name, "工作表自动筛选", omitted);
    }
    for (index, &(kind, data)) in records.iter().enumerate() {
        if discard_string_continuations && kind == 0x003c {
            continue;
        }
        discard_string_continuations = false;
        if extended && matches!(kind, 0x0221 | 0x0236) {
            // Group definitions can precede the anchor's String result.
            // Calamine only needs the scalar result and a private token stream.
            continue;
        }
        if extended && kind == 0x00e5 && !valid_merge_record(data) {
            omitted.push(format!(
                "工作表「{name}」的合并单元格记录 {index} 格式错误，已略过"
            ));
            rewrite_sheet = true;
            continue;
        }
        if extended && kind == 0x0200 && !valid_dimensions_record(data) {
            omitted.push(format!(
                "工作表「{name}」的行列范围记录 {index} 无效，已按实际单元格确定范围"
            ));
            rewrite_sheet = true;
            continue;
        }
        ensure!(
            kind != 0x0809,
            "UNSUPPORTED: worksheet contains an embedded BIFF substream"
        );
        let duplicate_formula = if extended && kind == 0x0006 {
            data.get(..4)
                .map(|header| (u32::from(word(header)), u32::from(word(&header[2..]))))
                .filter(|position| formulas.all.contains(position))
        } else {
            None
        };
        let invalid_value = extended
            && duplicate_formula.is_none()
            && invalid_cell_record(kind, data, shared_rich_strings);
        let damaged_batch = extended && damaged_multiple_cells(kind, data);
        let mut short_formula = [0; 20];
        let data = if extended
            && kind == 0x0006
            && duplicate_formula.is_none()
            && !invalid_value
            && data.len() < 20
        {
            // The coordinate, XF, and eight saved result bytes are complete.
            // Leave the token stream missing so the existing cache-only path
            // reports the lost formula and never passes it through to output.
            short_formula[..14].copy_from_slice(&data[..14]);
            short_formula.as_slice()
        } else {
            data
        };
        let blank = if invalid_value {
            let blank = data.get(..6).filter(|header| word(&header[2..]) < 256);
            if let Some(header) = blank {
                let address = rust_xlsxwriter::utility::row_col_to_cell(
                    u32::from(word(header)),
                    word(&header[2..]),
                );
                let reason = match kind {
                    0x00fd => "共享字符串索引缺失或越界",
                    0x0204 | 0x00d6 => "文本字段截断",
                    _ => "值无效",
                };
                omitted.push(format!(
                    "{name}!{address} 的{reason}（BIFF 记录类型 {kind:#06x}），已留空"
                ));
            } else {
                omitted.push(format!(
                    "工作表「{name}」的单元格记录 {index}（类型 {kind:#06x}）无法定位，已略过"
                ));
            }
            rewrite_sheet = true;
            blank
        } else {
            None
        };
        let continued = records.get(index + 1).is_some_and(|next| next.0 == 0x003c);
        match kind {
            _ if duplicate_formula.is_some() => {}
            _ if damaged_batch => {}
            _ if invalid_value => {
                if let Some(blank) = blank {
                    layout.read(0x0201, blank, notices, extended)?;
                }
            }
            0x00d6 if extended => {
                layout.read(kind, data, notices, extended)?;
                let parsed = if continued {
                    Err(anyhow::anyhow!("字符格式跨 BIFF 记录"))
                } else {
                    rich_label(data, styles)
                };
                if let Some((position, runs)) = optional_sheet_feature(
                    parsed,
                    name,
                    &format!("富文本的字符格式（BIFF 记录 {index}），仅保留文本"),
                    omitted,
                ) {
                    layout.rich_labels.insert(position, runs);
                }
            }
            0x00fd if extended => {
                layout.read(kind, data, notices, extended)?;
                if let Some(index) = data.get(6..10) {
                    let index = u32::from_le_bytes(index.try_into()?);
                    if let Some(entry) = shared_rich_strings.get(index) {
                        let position = (u32::from(word(data)), u32::from(word(&data[2..])));
                        let address = rust_xlsxwriter::utility::row_col_to_cell(
                            position.0,
                            position.1 as u16,
                        );
                        if !entry.rich_runs.is_empty() {
                            let segments = optional_sheet_feature(
                                rich_segments(
                                    &entry.text,
                                    &entry.rich_runs,
                                    styles,
                                    word(&data[4..]),
                                ),
                                name,
                                &format!("{address} 共享字符串字符格式"),
                                omitted,
                            );
                            if !segments.is_empty() {
                                layout.rich_labels.insert(position, segments);
                            }
                        }
                        if let Some(properties) = &entry.phonetics {
                            layout
                                .phonetics
                                .cells
                                .insert(address, (entry.text.clone(), properties.clone()));
                        }
                    }
                }
            }
            0x005e if extended => {
                formulas.needs_recalculation = true;
            }
            0x01aa if extended => custom_view = true,
            0x01ab if extended => custom_view = false,
            0x00ef if extended => {
                let parsed = (|| -> Result<_> {
                    ensure!(
                        !custom_view && !continued,
                        "注音设置属于自定义视图或跨 BIFF 记录"
                    );
                    ensure!(layout.phonetics.default.is_none(), "重复的工作表注音设置");
                    crate::phonetics::PhoneticProperties::sheet_default(data, styles).map(Some)
                })();
                layout.phonetics.default =
                    optional_sheet_feature(parsed, name, "注音显示设置", omitted)
                        .or(layout.phonetics.default.take());
            }
            0x0862 if extended => {
                let parsed = (|| -> Result<_> {
                    ensure!(!saw_tab_color, "重复的工作表标签颜色记录");
                    ensure!(!continued, "不支持跨 BIFF 记录的工作表标签颜色");
                    styles.sheet_tab_color(data, |error| {
                        omitted.push(format!(
                            "工作表「{name}」的扩展标签颜色未迁移，使用源调色板颜色：{error:#}"
                        ));
                    })
                })();
                if !saw_tab_color && parsed.is_ok() {
                    saw_tab_color = true;
                }
                if let Some(color) = optional_sheet_feature(parsed, name, "标签颜色", omitted) {
                    layout.tab_color = Some(color);
                }
            }
            0x089c if extended => {
                let parsed = (|| -> Result<_> {
                    ensure!(!custom_view, "不支持自定义视图的扩展页眉页脚");
                    ensure!(!continued, "不支持跨 BIFF 记录的扩展页眉页脚");
                    ensure!(
                        layout.extended_header_footer.is_none(),
                        "重复的默认视图扩展页眉页脚"
                    );
                    Ok(Some(crate::layout::ExtendedHeaderFooter::read(data)?))
                })();
                if let Some(mut header_footer) =
                    optional_sheet_feature(parsed, name, "扩展页眉页脚", omitted)
                {
                    let omitted_images = header_footer.remove_unsupported_images();
                    if omitted_images != 0 {
                        omitted.push(format!("工作表「{name}」的扩展页眉页脚省略 {omitted_images} 个图片占位，保留文字"));
                    }
                    layout.extended_header_footer = Some(header_footer);
                }
            }
            0x001a | 0x001b if extended => {
                let direction = if kind == 0x001b { "行" } else { "列" };
                let feature = format!("手工{direction}分页符（BIFF 记录 {index}）");
                if custom_view {
                    if data.len() > 2 {
                        omitted.push(format!("工作表「{name}」自定义视图的{feature}未迁移"));
                    }
                } else {
                    let skipped = optional_sheet_feature(
                        layout.read_page_breaks(kind, data),
                        name,
                        &feature,
                        omitted,
                    );
                    if skipped != 0 {
                        omitted.push(format!(
                            "工作表「{name}」的{feature}有 {skipped} 项为局部或无效分页，未迁移"
                        ));
                    }
                }
            }
            0x0014
            | 0x0015
            | 0x0026..=0x002b
            | 0x0041
            | 0x0081
            | 0x0083
            | 0x0084
            | 0x00a1
            | 0x023e
                if extended =>
            {
                optional_sheet_feature(
                    layout.read(kind, data, notices, extended),
                    name,
                    &format!("视图或打印设置（BIFF 记录 {index}，类型 {kind:#06x}）"),
                    omitted,
                );
            }
            0x0208 | 0x0225 | 0x007d | 0x0099 | 0x0055 if extended => {
                optional_sheet_feature(
                    layout.read(kind, data, notices, extended),
                    name,
                    &format!("行列格式（BIFF 记录 {index}，类型 {kind:#06x}）"),
                    omitted,
                );
            }
            0x01ba if extended => {
                if let Err(error) = layout.read(kind, data, notices, extended) {
                    invalid_code_name = true;
                    omitted.push(format!(
                        "工作表「{name}」的 VBA CodeName 无法迁移：{error:#}"
                    ));
                }
            }
            0x0012 | 0x0013 | 0x0063 | 0x00dd | 0x0867 if extended => {
                optional_sheet_feature(
                    layout.protection.read(kind, data),
                    name,
                    &format!("工作表保护（BIFF 记录 {index}，类型 {kind:#06x}）"),
                    omitted,
                );
            }
            0x0868 if extended => {
                let continued_range = data.get(12..14) == Some(&[2, 0])
                    && records
                        .get(index + 1)
                        .is_some_and(|next| matches!(next.0, 0x003c | 0x0812));
                let parsed = if continued_range {
                    Err(anyhow::anyhow!("不支持跨 BIFF 记录的可编辑区域"))
                } else {
                    layout.protection.read(kind, data)
                };
                // Omit only the edit exception. Keep the worksheet protection
                // and cell locks intact, so an unreadable grant cannot unlock cells.
                optional_sheet_feature(
                    parsed,
                    name,
                    &format!("局部编辑权限（BIFF 记录 {index}）"),
                    omitted,
                );
            }
            0x01b8 | 0x0800 if extended => {
                let parsed = if continued {
                    Err(anyhow::anyhow!("不支持跨 BIFF 记录的超链接"))
                } else {
                    layout.hyperlinks.read(kind, data)
                };
                optional_sheet_feature(parsed, name, &format!("超链接记录 {index}"), omitted);
            }
            0x01b2 | 0x01be if extended => {
                let parsed = if continued {
                    Err(anyhow::anyhow!("不支持跨 BIFF 记录的数据验证"))
                } else {
                    layout.validations.read(
                        kind,
                        data,
                        |operand| {
                            workbook
                                .names
                                .check_reference(operand, workbook.tab)
                                .map(str::to_owned)
                        },
                        |index| workbook.local_reference_sheet(index),
                    )
                };
                if optional_sheet_feature(parsed, name, &format!("数据验证记录 {index}"), omitted)
                {
                    notices.insert("数据验证忽略了源规则类型不使用的公式参数");
                }
            }
            _ => layout.read(kind, data, notices, extended)?,
        }
        if kind == 0x04bc {
            continue;
        }
        if let Some((row, col)) = expects_string.take() {
            if !extended {
                ensure!(
                    kind == 0x0207,
                    "UNSUPPORTED: {name}: invalid or missing formula String cache"
                );
            }
            let result = if kind == 0x0207 {
                if extended && continued {
                    match join_formula_string_cache(data, &records[index + 1..]) {
                        Ok(body) => {
                            let output = expanded
                                .as_mut()
                                .context("missing private buffer for continued formula cache")?;
                            write_record(output, kind, &body)?;
                            rewrite_sheet = true;
                            discard_string_continuations = true;
                            continue;
                        }
                        Err(error) => Err(error),
                    }
                } else {
                    check_string_cache(data).and_then(|()| {
                        if extended && data[2] == 1 {
                            unicode(&data[3..], usize::from(word(data)), 1)?;
                        }
                        Ok(())
                    })
                }
            } else {
                Err(anyhow::anyhow!("缺少紧随公式的 BIFF String 记录"))
            };
            if let Err(error) = result {
                let address = rust_xlsxwriter::utility::row_col_to_cell(row, col as u16);
                if !extended {
                    return Err(error)
                        .with_context(|| format!("UNSUPPORTED: {name}: formula String cache"));
                }
                omitted.push(format!("{name}!{address} 的公式缓存已留空：{error:#}"));
                if kind == 0x0207 {
                    rewrite_sheet = true;
                    discard_string_continuations = true;
                    continue;
                }
            }
        } else if kind == 0x0207 {
            ensure!(
                extended,
                "UNSUPPORTED: {name}: invalid or missing formula String cache"
            );
            omitted.push(format!(
                "工作表「{name}」的 BIFF String 记录 {index} 无对应公式，已略过"
            ));
            rewrite_sheet = true;
            discard_string_continuations = true;
            continue;
        }
        if let Some((row, col)) = duplicate_formula {
            let address = rust_xlsxwriter::utility::row_col_to_cell(row, col as u16);
            omitted.push(format!(
                "{name}!{address} 有重复公式记录，保留首条可定位且有完整缓存字段的记录"
            ));
            // Do not set expects_string for the ignored record. Any following
            // String belongs to no retained formula and is dropped above.
            rewrite_sheet = true;
            continue;
        }
        if damaged_batch {
            let output = expanded
                .as_mut()
                .context("missing private buffer for damaged BIFF cell record")?;
            rewrite_sheet = true;
            match multiple_cell_payload(kind, data) {
                Some(cells) => {
                    let row = word(data);
                    let first = word(&data[2..]);
                    for (column, entry) in (first..).zip(cells.chunks_exact(6)) {
                        let mut cell = [0; 10];
                        cell[..2].copy_from_slice(&row.to_le_bytes());
                        cell[2..4].copy_from_slice(&column.to_le_bytes());
                        cell[4..].copy_from_slice(entry);
                        let (kind, body) = if valid_rk(&entry[2..]) {
                            (0x027e, cell.as_slice())
                        } else {
                            let address = rust_xlsxwriter::utility::row_col_to_cell(u32::from(row), column);
                            omitted.push(format!(
                                "{name}!{address} 的批量压缩数值无效，已留空"
                            ));
                            (0x0201, &cell[..6])
                        };
                        layout.read(kind, body, notices, extended)?;
                        write_record(output, kind, body)?;
                    }
                }
                None => omitted.push(format!(
                    "工作表「{name}」的批量单元格记录 {index}（类型 {kind:#06x}）坐标或数量不一致，已略过"
                )),
            }
            continue;
        }
        let mut replacement = None;
        if kind == 0x0006 && !invalid_value {
            let (position, flags) = formula_header(data)?;
            let address = rust_xlsxwriter::utility::row_col_to_cell(position.0, position.1 as u16);
            ensure!(
                formulas.all.insert(position),
                "{name}!{address}: duplicate Formula record"
            );
            expects_string = (data[12..14] == [0xff, 0xff] && data[6] == 0).then_some(position);
            let unusable_cache = extended && !valid_scalar_formula_cache(data[6..14].try_into()?);
            if unusable_cache {
                omitted.push(format!(
                    "{name}!{address} 的公式缓存编码无效或不受支持，已留空"
                ));
            }
            let context = || format!("UNSUPPORTED: {name}!{address}");
            let group_member = (extended && !static_macro_sheet && flags & 8 == 0)
                .then(|| {
                    formula_tokens(data, 20)
                        .ok()
                        .and_then(formula_groups::member_anchor)
                })
                .flatten();
            let mut checked = || {
                let tokens = formula_tokens(data, 20)?;
                if flags & 8 == 0 || workbook.is_future_call(tokens)? {
                    return checked_tokens(tokens, workbook, None);
                }
                let anchor = shared_anchor(tokens).with_context(context)?;
                let group = groups.get_mut(&anchor).with_context(|| {
                    format!("{}: shared formula has no ShrFmla anchor", context())
                })?;
                ensure!(
                    index >= group.anchor_record && group.contains(position),
                    "{}: shared formula member is out of order or outside its ShrFmla range",
                    context()
                );
                let (tokens, external_areas, external_cache_references) =
                    checked_tokens(group.tokens, workbook, Some(position)).with_context(context)?;
                group.seen += 1;
                Ok((tokens, external_areas, external_cache_references))
            };
            let (tokens, external_areas, external_cache_references) = if static_macro_sheet {
                formulas.omitted.insert(position);
                // Decode the cache but never export an XLM cell as an OOXML formula.
                (Some(vec![0x1e, 0, 0]), Vec::new(), Vec::new())
            } else if let Some((_, anchor)) = group_member {
                let private_placeholder = || (Some(vec![0x1e, 0, 0]), Vec::new(), Vec::new());
                match definitions.get(&anchor) {
                    Some(definition) if position == anchor => {
                        let decoded = match &definition.group.kind {
                            GroupKind::Array { literal: None } => {
                                let tokens = definition.tokens.context("缺少数组公式操作数")?;
                                checked_tokens(tokens, workbook, None).map(
                                    |(rewritten, areas, refs)| {
                                        (
                                            Some(rewritten.unwrap_or_else(|| tokens.to_vec())),
                                            areas,
                                            refs,
                                        )
                                    },
                                )
                            }
                            _ => Ok(private_placeholder()),
                        };
                        match decoded {
                            Ok(decoded) => {
                                if !definition.group.is_array() {
                                    formulas.omitted.insert(position);
                                }
                                formulas.groups.insert(anchor, definition.group.clone());
                                decoded
                            }
                            Err(error) => {
                                omitted.push(format!(
                                    "{name}!{} 的数组公式未迁移，仅保留可读取的原缓存：{error:#}",
                                    definition.group.range.address()
                                ));
                                formulas.omitted.insert(position);
                                private_placeholder()
                            }
                        }
                    }
                    _ => {
                        if !has_group_records {
                            omitted.push(format!(
                                "{name}!{address} 缺少对应的数组公式或模拟运算表定义，仅保留可读取的原缓存"
                            ));
                        }
                        formulas.omitted.insert(position);
                        private_placeholder()
                    }
                }
            } else {
                match checked() {
                    Ok(decoded) => decoded,
                    Err(error) if extended => {
                        omitted.push(format!(
                            "{name}!{address} 的公式未迁移，仅保留可读取的原缓存：{error:#}"
                        ));
                        formulas.omitted.insert(position);
                        // Private Calamine input only. Never attempt to decode
                        // the unsupported original tokens.
                        (Some(vec![0x1e, 0, 0]), Vec::new(), Vec::new())
                    }
                    Err(error) => return Err(error).with_context(context),
                }
            };
            formulas
                .external_cache_references
                .extend(external_cache_references);
            if extended && !external_areas.is_empty() {
                formulas
                    .external_area_references
                    .insert(position, external_areas.into_iter().collect());
            }
            if tokens.is_some() || unusable_cache {
                rewrite_sheet = true;
                let mut body = data[..20].to_vec();
                if unusable_cache {
                    // Calamine treats this marker without a subsequent String
                    // record as an absent cached value. It remains private.
                    body[6..14].copy_from_slice(&[0, 0, 0, 0, 0, 0, 0xff, 0xff]);
                }
                if let Some(tokens) = tokens {
                    body[14..16].copy_from_slice(&(flags & !8).to_le_bytes());
                    body.extend_from_slice(&u16::try_from(tokens.len())?.to_le_bytes());
                    body.extend_from_slice(&tokens);
                } else {
                    body.extend_from_slice(&data[20..]);
                }
                replacement = Some(body);
            }
        }
        if let Some(output) = &mut expanded {
            if invalid_value {
                if let Some(blank) = blank {
                    write_record(output, 0x0201, blank)?;
                }
            } else {
                write_record(output, kind, replacement.as_deref().unwrap_or(data))?;
            }
        }
    }
    if invalid_code_name {
        layout.vba_name = Some(String::new());
    }
    layout
        .validations
        .report_rule_count(|message| omitted.push(format!("工作表「{name}」的{message}")));
    if extended {
        layout
            .repair_optional_layout(|message| omitted.push(format!("工作表「{name}」：{message}")));
    }
    if formulas.needs_recalculation {
        omitted.push(format!(
            "工作表「{name}」在源文件保存时仍待重算，已保留可读取的公式缓存，结果可能过期"
        ));
    }
    for (anchor, group) in groups {
        if extended && group.expected != 0 && group.seen != usize::from(group.expected) {
            omitted.push(format!(
                "工作表「{name}」的共享公式组 {anchor:?} 声明 {} 个成员，迁移了 {} 个可读取的公式",
                group.expected, group.seen
            ));
            continue;
        }
        ensure!(
            // Some producers save cUse=0. Membership still comes from each
            // actual Formula record's PtgExp, never from filling its bounding rectangle.
            group.expected == 0 || group.seen == usize::from(group.expected),
            "UNSUPPORTED: {name}: incomplete shared formula group at {anchor:?}: expected {}, got {}",
            group.expected,
            group.seen
        );
    }
    Ok((
        formulas,
        source.len() - remaining.len(),
        expanded.filter(|_| rewrite_sheet),
        layout,
    ))
}

fn optional_sheet_feature<T: Default>(
    parsed: Result<T>,
    sheet: &str,
    feature: &str,
    omitted: &mut Vec<String>,
) -> T {
    match parsed {
        Ok(feature) => feature,
        Err(error) => {
            omitted.push(format!("工作表「{sheet}」的{feature}未迁移：{error:#}"));
            T::default()
        }
    }
}

fn rich_label(
    data: &[u8],
    styles: &StyleRecords<'_>,
) -> Result<Option<(Position, Vec<(Format, String)>)>> {
    let header = data.get(..9).context("truncated BIFF8 RString header")?;
    let units = usize::from(word(&header[6..]));
    let encoding = header[8];
    ensure!(encoding <= 1, "invalid BIFF8 RString string encoding");
    let (text, runs) = data[9..]
        .split_at_checked(units * (1 + usize::from(encoding)))
        .context("truncated BIFF8 RString text")?;
    let count = usize::from(word(runs.get(..2).context("missing RString run count")?));
    ensure!(runs.len() == 2 + count * 4, "invalid RString run length");
    if count == 0 {
        return Ok(None);
    }
    let text = unicode(text, units, encoding)?;
    let segments = rich_segments(&text, &runs[2..], styles, word(&header[4..]))?;
    let position = (u32::from(word(header)), u32::from(word(&header[2..])));
    Ok((!segments.is_empty()).then_some((position, segments)))
}

fn rich_segments(
    text: &str,
    runs: &[u8],
    styles: &StyleRecords<'_>,
    xf: u16,
) -> Result<Vec<(Format, String)>> {
    // Run offsets index UTF-16 code units, not UTF-8 bytes or Unicode scalars.
    let mut offsets = BTreeMap::new();
    let mut offset = 0;
    for (byte, ch) in text.char_indices() {
        offsets.insert(offset, byte);
        offset += ch.len_utf16();
    }
    offsets.insert(offset, text.len());
    let mut segments = Vec::with_capacity(runs.len() / 4 + 1);
    let mut previous_offset = None;
    let mut start = 0;
    let mut font = None;
    for run in runs.chunks_exact(4) {
        let offset = usize::from(word(run));
        ensure!(
            previous_offset.is_none_or(|previous| offset > previous),
            "rich-text runs out of order"
        );
        let end = *offsets
            .get(&offset)
            .context("invalid rich-text run offset")?;
        if end > start {
            let format = match font {
                Some(index) => styles.indexed_font(index)?,
                None => styles.cell_font(xf)?,
            };
            segments.push((format, text[start..end].to_owned()));
        }
        previous_offset = Some(offset);
        start = end;
        font = Some(word(&run[2..]));
    }
    if start < text.len() {
        let format = styles.indexed_font(font.context("missing rich-text font")?)?;
        segments.push((format, text[start..].to_owned()));
    }
    Ok(segments)
}

fn valid_merge_record(data: &[u8]) -> bool {
    data.get(..2).is_some_and(|header| {
        let count = usize::from(word(header));
        count <= 1026 && data.len() == 2 + count * 8
    })
}

fn valid_dimensions_record(data: &[u8]) -> bool {
    let (first_row, end_row, columns) = match data.len() {
        10 => (
            u32::from(word(data)),
            u32::from(word(&data[2..])),
            &data[4..],
        ),
        14 | 16 => (
            u32::from_le_bytes([data[0], data[1], data[2], data[3]]),
            u32::from_le_bytes([data[4], data[5], data[6], data[7]]),
            &data[8..],
        ),
        _ => return false,
    };
    let first_col = word(columns);
    let end_col = word(&columns[2..]);
    // DIMENSIONS uses exclusive upper bounds. Calamine reserves storage using
    // this hint before it has read the cells, so reversed bounds must not reach it.
    (first_row == 0 && end_row == 0 && first_col == 0 && end_col == 0)
        || (first_row < end_row && end_row <= 65_536 && first_col < end_col && end_col <= 256)
}

pub(super) fn formula_record(body: &[u8]) -> Result<(Position, u16, &[u8])> {
    let (position, flags) = formula_header(body)?;
    let tokens = formula_tokens(body, 20)?;
    Ok((position, flags, tokens))
}

fn formula_header(body: &[u8]) -> Result<(Position, u16)> {
    ensure!(body.len() >= 20, "truncated formula record");
    let position = (u32::from(word(body)), u32::from(word(&body[2..])));
    ensure!(position.1 < 256, "invalid BIFF8 formula column");
    Ok((position, word(&body[14..])))
}

fn valid_scalar_formula_cache(cache: [u8; 8]) -> bool {
    match cache {
        [0 | 3, .., 0xff, 0xff] | [1, _, 0 | 1, .., 0xff, 0xff] => true,
        [2, _, code, .., 0xff, 0xff] => crate::biff_names::error_literal(code).is_ok(),
        [_, .., 0xff, 0xff] => false,
        _ => f64::from_le_bytes(cache).is_finite(),
    }
}

fn invalid_cell_record(kind: u16, data: &[u8], shared_rich_strings: &SharedRichStrings) -> bool {
    let valid_column = || data.get(2..4).is_some_and(|column| word(column) < 256);
    match kind {
        0x0006 => !valid_column() || data.len() < 14,
        0x027e => !valid_column() || data.get(6..10).is_none_or(|rk| !valid_rk(rk)),
        0x00fd => {
            !valid_column()
                || data.get(6..10).is_none_or(|index| {
                    shared_rich_strings.definitely_missing(u32::from_le_bytes([
                        index[0], index[1], index[2], index[3],
                    ]))
                })
        }
        0x0204 | 0x00d6 => {
            !valid_column()
                || match data.get(6..) {
                    Some([0, 0]) => false, // The legacy short spelling of an empty string.
                    Some([lo, hi, flags, text @ ..]) => {
                        let units = usize::from(u16::from_le_bytes([*lo, *hi]));
                        text.len() < units * (1 + usize::from(*flags & 1))
                    }
                    _ => true,
                }
        }
        0x0203 => {
            !valid_column()
                || data
                    .get(6..14)
                    .and_then(|raw| <[u8; 8]>::try_from(raw).ok())
                    .is_none_or(|raw| !f64::from_le_bytes(raw).is_finite())
        }
        0x0205 => {
            !valid_column()
                || match data.get(6..8) {
                    Some([0 | 1, 0]) => false,
                    Some([code, 1]) => crate::biff_names::error_literal(*code).is_err(),
                    _ => true,
                }
        }
        _ => false,
    }
}

fn valid_rk(bytes: &[u8]) -> bool {
    let raw = u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]);
    raw & 2 != 0 || f64::from_bits(u64::from(raw & !3) << 32).is_finite()
}

fn multiple_cell_payload(kind: u16, data: &[u8]) -> Option<&[u8]> {
    let payload = data.get(4..data.len().checked_sub(2)?)?;
    let first = word(&data[2..]);
    let last = word(&data[data.len() - 2..]);
    let step = if kind == 0x00bd { 6 } else { 2 };
    (first <= last && last < 256 && payload.len() == step * usize::from(last - first + 1))
        .then_some(payload)
}

fn damaged_multiple_cells(kind: u16, data: &[u8]) -> bool {
    match kind {
        0x00bd => multiple_cell_payload(kind, data)
            .is_none_or(|payload| payload.chunks_exact(6).any(|entry| !valid_rk(&entry[2..]))),
        0x00be => multiple_cell_payload(kind, data).is_none(),
        _ => false,
    }
}

fn formula_tokens(body: &[u8], length_offset: usize) -> Result<&[u8]> {
    let field = body
        .get(length_offset..)
        .context("truncated formula record")?;
    ensure!(
        field.len() >= 2 && usize::from(word(field)) == field.len() - 2,
        "truncated or supplementary formula data"
    );
    Ok(&field[2..])
}

fn shared_anchor(tokens: &[u8]) -> Result<Position> {
    ensure!(
        tokens.len() == 5 && tokens[0] == 0x01,
        "invalid shared formula PtgExp"
    );
    let col = word(&tokens[3..]);
    ensure!(col < 256, "invalid shared formula PtgExp column");
    Ok((u32::from(word(&tokens[1..])), u32::from(col)))
}

fn check_string_cache(data: &[u8]) -> Result<()> {
    ensure!(data.len() >= 3 && data[2] <= 1, "invalid String header");
    let width = usize::from(data[2]) + 1;
    ensure!(
        data.len() == 3 + usize::from(word(data)) * width,
        "truncated or continued String cache"
    );
    Ok(())
}

fn join_formula_string_cache(data: &[u8], following: &[(u16, &[u8])]) -> Result<Vec<u8>> {
    let header = data.get(..3).context("truncated formula String header")?;
    let count = usize::from(word(header));
    ensure!(
        count <= 32_767,
        "formula String exceeds the BIFF8 character limit"
    );
    let mut units = Vec::with_capacity(count);
    let parts = std::iter::once(&data[2..]).chain(
        following
            .iter()
            .take_while(|(kind, _)| *kind == 0x003c)
            .map(|&(_, data)| data),
    );
    for (index, part) in parts.enumerate() {
        let (&flag, chars) = part
            .split_first()
            .context("empty formula String continuation")?;
        ensure!(
            flag <= 1 && (index == 0 || !chars.is_empty()),
            "invalid formula String continuation"
        );
        if flag == 1 {
            ensure!(
                chars.len() % 2 == 0,
                "partial UTF-16 unit in formula String cache"
            );
            units.extend(chars.chunks_exact(2).map(word));
        } else {
            units.extend(chars.iter().copied().map(u16::from));
        }
        ensure!(
            units.len() <= count,
            "extra data in formula String continuation"
        );
    }
    ensure!(
        units.len() == count,
        "truncated continued formula String cache"
    );
    let text = String::from_utf16(&units).context("invalid UTF-16 in formula String cache")?;
    crate::package::escape_text(&text)
        .context("formula String cache cannot be written to OOXML")?;
    let wide = units.iter().any(|&unit| unit > 255);
    let mut body = header[..2].to_vec();
    body.push(u8::from(wide));
    if wide {
        body.extend(units.into_iter().flat_map(u16::to_le_bytes));
    } else {
        body.extend(units.into_iter().map(|value| value as u8));
    }
    ensure!(
        body.len() <= usize::from(u16::MAX),
        "formula String cache exceeds a private BIFF record"
    );
    Ok(body)
}

pub(super) fn write_record(destination: &mut Vec<u8>, kind: u16, body: &[u8]) -> Result<()> {
    destination.extend_from_slice(&kind.to_le_bytes());
    destination.extend_from_slice(&u16::try_from(body.len())?.to_le_bytes());
    destination.extend_from_slice(body);
    Ok(())
}

fn check_bof(bytes: &mut &[u8], substream: u16) -> Result<()> {
    let (kind, data) = record(bytes)?;
    validate_bof(kind, data, substream)
}

fn validate_bof(kind: u16, data: &[u8], substream: u16) -> Result<()> {
    ensure!(
        kind == 0x0809 && data.len() >= 4 && word(data) == 0x0600 && word(&data[2..]) == substream,
        "UNSUPPORTED: expected a BIFF8 worksheet or workbook substream"
    );
    Ok(())
}

pub(super) fn record<'a>(bytes: &mut &'a [u8]) -> Result<(u16, &'a [u8])> {
    let header = bytes.get(..4).context("truncated BIFF record header")?;
    let end = 4 + usize::from(word(&header[2..]));
    let data = bytes.get(4..end).context("truncated BIFF record payload")?;
    *bytes = &bytes[end..];
    Ok((word(header), data))
}

pub(super) fn word(bytes: &[u8]) -> u16 {
    u16::from_le_bytes([bytes[0], bytes[1]])
}

pub(super) fn unicode(data: &[u8], len: usize, options: u8) -> Result<String> {
    match options {
        0 => Ok(data
            .get(..len)
            .context("truncated BIFF string")?
            .iter()
            .map(|&b| char::from(b))
            .collect()),
        1 => Ok(String::from_utf16(
            &data
                .get(..len * 2)
                .context("truncated BIFF string")?
                .chunks_exact(2)
                .map(word)
                .collect::<Vec<_>>(),
        )?),
        _ => bail!("unsupported BIFF string flags"),
    }
}

// Calamine does the actual decoding. This walk rejects forms that it can
// flatten or misread without an error, and bounds-checks its token operands.
struct FormulaContext<'a> {
    tab: usize,
    extended: bool,
    static_macro_sheet: bool,
    sheet_names: &'a [&'a str],
    books: &'a [bool],
    refs: &'a [(u16, u16, u16)],
    names: &'a Names,
    future_functions: &'a BTreeMap<usize, String>,
    links: &'a LinkRecords,
    link_labels: &'a mut ReferenceLabels,
}

impl FormulaContext<'_> {
    fn is_future_call(&self, tokens: &[u8]) -> Result<bool> {
        if self.future_functions.is_empty() || !matches!(tokens.first(), Some(0x23 | 0x43 | 0x63)) {
            return Ok(false);
        }
        let operand = tokens.get(1..5).context("truncated future function selector")?;
        let Some(index) = (u32::from_le_bytes(operand.try_into()?) as usize).checked_sub(1) else {
            return Ok(false);
        };
        let Some(name) = self.future_functions.get(&index) else {
            return Ok(false);
        };
        let call = &tokens[tokens.len().saturating_sub(4)..];
        ensure!(
            tokens.len() > 9 && matches!(call, [0x22 | 0x42 | 0x62, count, 0xff, 0]
                if count.checked_sub(1).is_some_and(|args| crate::biff_names::future_function_arity(name, args))),
            "unverified BIFF8 future function call: {name}"
        );
        Ok(true)
    }

    fn local_reference_sheet(&self, index: u16) -> Result<String> {
        let &(book, first, last) = self
            .refs
            .get(usize::from(index))
            .context("unknown BIFF sheet reference")?;
        ensure!(
            first == last && self.books.get(usize::from(book)) == Some(&true),
            "UNSUPPORTED: BIFF reference to multiple sheets or an external workbook"
        );
        self.sheet_names
            .get(usize::from(first))
            .map(|name| (*name).to_owned())
            .context("missing BIFF target sheet")
    }
}

fn checked_tokens(
    tokens: &[u8],
    workbook: &mut FormulaContext<'_>,
    member: Option<Position>,
) -> Result<(
    Option<Vec<u8>>,
    Vec<String>,
    Vec<(usize, ExternalCacheReference)>,
)> {
    let future_call = workbook.is_future_call(tokens)?;
    let compatibility = if future_call {
        None
    } else {
        workbook.names.rewrite_future_iferror(tokens)?
    };
    let mut tokens = compatibility.as_deref().unwrap_or(tokens);
    let original_length = tokens.len();
    let rewrite = future_call || compatibility.is_some() || member.is_some() || !workbook.links.links.is_empty();
    ensure!(!tokens.is_empty(), "empty formula token stream");
    let mut expanded = Vec::new();
    let mut external_area_references = Vec::new();
    let mut external_cache_references = Vec::new();
    let mut iferror_operands = 0usize;
    while let Some((&token, data)) = tokens.split_first() {
        let mut link_label = None;
        if member.is_some()
            && matches!(
                token,
                0x0f..=0x11
                    | 0x2a
                    | 0x4a
                    | 0x6a
                    | 0x2b
                    | 0x4b
                    | 0x6b
                    | 0x3a
                    | 0x5a
                    | 0x7a
                    | 0x3b
                    | 0x5b
                    | 0x7b
            )
        {
            bail!("invalid token 0x{token:02x} in shared formula");
        }
        let len = match token {
            0x01 | 0x02 => bail!("unexpected shared, array or data-table formula token"),
            0x03..=0x16 => 0,
            0x17 => {
                let header = data.get(..2).context("truncated PtgStr")?;
                let count = usize::from(header[0]);
                let options = header[1];
                let value = unicode(&data[2..], count, options)?;
                ensure!(!value.contains('"'), "formula string with embedded quotes");
                2 + count * (usize::from(options) + 1)
            }
            0x19 => {
                let attr = data.get(..3).context("truncated PtgAttr")?;
                match attr[0] {
                    0x01 | 0x02 | 0x08 | 0x10 | 0x20 | 0x21 | 0x40 | 0x41 => 3,
                    0x04 => 3 + 2 * (usize::from(word(&attr[1..])) + 1),
                    _ => bail!("unsupported PtgAttr 0x{:02x}", attr[0]),
                }
            }
            0x1c | 0x1d => 1,
            0x1e | 0x21 | 0x41 | 0x61 => 2,
            0x22 | 0x42 | 0x62 => {
                let operand = data.get(..3).context("truncated function call")?;
                ensure!(
                    word(&operand[1..]) != 255 || (future_call && tokens.len() == 4),
                    "unsupported external or user-defined function call"
                );
                3
            }
            0x23 | 0x43 | 0x63 => {
                let index = data.get(..4).context("truncated PtgName")?;
                if !future_call || tokens.len() != original_length {
                    workbook.names.check_reference(index, workbook.tab)?;
                }
                4
            }
            0x24 | 0x44 | 0x64 | 0x2a | 0x4a | 0x6a | 0x2c | 0x4c | 0x6c => 4,
            0x1f | 0x25 | 0x45 | 0x65 | 0x2b | 0x4b | 0x6b | 0x2d | 0x4d | 0x6d => 8,
            0x39 | 0x59 | 0x79 if workbook.extended => {
                let operand = data.get(..6).context("truncated PtgNameX")?;
                let &(book, first, last) = workbook
                    .refs
                    .get(usize::from(word(operand)))
                    .context("unknown PtgNameX sheet reference")?;
                let index = u32::from_le_bytes(operand[2..].try_into()?);
                let label = workbook.links.formula_name(book, first, last, index)?;
                link_label = Some(workbook.link_labels.index(label)?);
                6
            }
            0x3a | 0x5a | 0x7a | 0x3b | 0x5b | 0x7b => {
                let i = word(data.get(..2).context("truncated cross-sheet reference")?);
                let &(book, first, last) = workbook
                    .refs
                    .get(usize::from(i))
                    .context("unknown cross-sheet reference")?;
                let internal = workbook.books.get(usize::from(book)) == Some(&true);
                ensure!(
                    first == last || (workbook.extended && !internal),
                    "unsupported multi-sheet reference"
                );
                let len = if token & 1 == 0 { 6 } else { 10 };
                if internal {
                    ensure!(
                        usize::from(first) < workbook.sheet_names.len(),
                        "unresolved internal reference"
                    );
                } else {
                    let address = data
                        .get(2..len)
                        .context("truncated external reference operand")?;
                    let label = workbook
                        .links
                        .formula_reference(book, first, last, address)?;
                    if workbook.extended {
                        external_cache_references
                            .push(workbook.links.cache_reference(book, first, last, address)?);
                    }
                    if workbook.extended && matches!(token, 0x3b | 0x5b | 0x7b) {
                        if let Some((_, address)) = label.rsplit_once('!') {
                            if let Some((first, last)) = address.split_once(':') {
                                if first != last {
                                    external_area_references.push(address.to_owned());
                                }
                            }
                        }
                    }
                    link_label = Some(workbook.link_labels.index(label)?);
                }
                len
            }
            _ => bail!("unsupported BIFF formula token 0x{token:02x}"),
        };
        let operand = data.get(..len).context("truncated formula operand")?;
        if compatibility.is_some() {
            let arity = match token {
                0x03..=0x0e => 2,
                0x12..=0x15 => 1,
                0x17
                | 0x1c..=0x1f
                | 0x23..=0x25
                | 0x43..=0x45
                | 0x63..=0x65
                | 0x2c..=0x2d
                | 0x4c..=0x4d
                | 0x6c..=0x6d
                | 0x39
                | 0x3a..=0x3b
                | 0x59
                | 0x5a..=0x5b
                | 0x79
                | 0x7a..=0x7b => 0,
                0x22 | 0x42 | 0x62
                    if data.len() == len
                        && operand[0] == 2
                        && word(&operand[1..]) == IFERROR_INDEX
                        && iferror_operands == 2 =>
                {
                    2
                }
                _ => bail!("unsupported IFERROR compatibility argument expression"),
            };
            ensure!(
                iferror_operands >= arity,
                "invalid IFERROR compatibility arguments"
            );
            iferror_operands = iferror_operands + 1 - arity;
        }
        if let Some(index) = link_label {
            expanded.push((token & 0x60) | 3); // PtgName with the original operand class.
            expanded.extend_from_slice(&index.to_le_bytes());
            tokens = &data[len..];
            continue;
        }
        match (token & 0x1f, member) {
            (0x0c | 0x0d, Some(position)) if token >= 0x20 => {
                // PtgRefN/PtgAreaN -> PtgRef/PtgArea, preserving the operand class.
                expanded.push(token - 8);
                let count = len / 4;
                let mut address = [0; 8];
                for index in 0..count {
                    let row = word(&operand[index * 2..]);
                    let col_offset = 2 * (count + index);
                    let col = word(&operand[col_offset..]);
                    let (row, col) = resolve_relative(position, row, col)?;
                    address[index * 2..index * 2 + 2].copy_from_slice(&row.to_le_bytes());
                    address[col_offset..col_offset + 2].copy_from_slice(&col.to_le_bytes());
                }
                expanded.extend_from_slice(&address[..len]);
            }
            (0x0c | 0x0d, None) if token >= 0x20 => {
                bail!("relative-offset token outside shared formula")
            }
            (0x04 | 0x05, Some(_)) if token >= 0x20 => {
                for pair in operand[len / 2..].chunks_exact(2) {
                    ensure!(
                        word(pair) < 256,
                        "shared formula absolute reference has relative flags or invalid column"
                    );
                }
                expanded.push(token);
                expanded.extend_from_slice(operand);
            }
            _ if rewrite => {
                expanded.push(token);
                expanded.extend_from_slice(operand);
            }
            _ => {}
        }
        tokens = &data[len..];
    }
    Ok((
        rewrite.then_some(expanded),
        external_area_references,
        external_cache_references,
    ))
}

fn resolve_relative(
    (row, col): Position,
    encoded_row: u16,
    encoded_col: u16,
) -> Result<(u16, u16)> {
    let flags = encoded_col & 0xc000;
    let col_bits = encoded_col & 0x3fff;
    let new_row = if flags & 0x8000 != 0 {
        (row as u16).wrapping_add(encoded_row)
    } else {
        encoded_row
    };
    let new_col = if flags & 0x4000 != 0 {
        // Sign-extend the low 14 bits, then wrap at the BIFF8 sheet boundary.
        let offset = i32::from(((col_bits << 2) as i16) >> 2);
        ensure!(
            (-255..=255).contains(&offset),
            "invalid shared formula column offset"
        );
        (col as i32 + offset).rem_euclid(256) as u16
    } else {
        ensure!(col_bits < 256, "invalid shared formula absolute column");
        col_bits
    };
    Ok((new_row, new_col | flags))
}

#[cfg(test)]
pub(super) fn write_fixture_formats(workbook: &mut Vec<u8>, number_format: u16) -> Result<()> {
    let mut font = [0; 21];
    font[..2].copy_from_slice(&200_u16.to_le_bytes());
    font[4..6].copy_from_slice(&64_u16.to_le_bytes());
    font[6..8].copy_from_slice(&400_u16.to_le_bytes());
    font[14] = 5;
    font[16..].copy_from_slice(b"Arial");
    write_record(workbook, 0x0031, &font)?;
    let mut xf = [0; 20];
    xf[2..4].copy_from_slice(&number_format.to_le_bytes());
    xf[4] = 1;
    write_record(workbook, 0x00e0, &xf)
}

#[cfg(test)]
mod tests {
    use super::{
        output_extension, parse_calc_mode, resolve_relative, vba, write_fixture_formats,
        write_record, CalcMode,
    };
    use anyhow::{Context, Result};
    use std::io::{Cursor, Read, Write};
    use std::path::Path;

    fn calc_mode_fixture(mode: Option<u16>) -> Result<Vec<u8>> {
        let mut stream = Vec::new();
        let mut bof = [0; 16];
        bof[..4].copy_from_slice(&[0, 6, 5, 0]);
        write_record(&mut stream, 0x0809, &bof)?;
        write_fixture_formats(&mut stream, 0)?;
        if let Some(mode) = mode {
            write_record(&mut stream, 0x000d, &mode.to_le_bytes())?;
        }
        let sheet_offset = stream.len() + 4;
        write_record(&mut stream, 0x0085, b"\0\0\0\0\0\0\x04\0Data")?;
        write_record(&mut stream, 0x000a, &[])?;
        let sheet_start = u32::try_from(stream.len())?;
        stream[sheet_offset..sheet_offset + 4].copy_from_slice(&sheet_start.to_le_bytes());
        bof[2] = 0x10;
        write_record(&mut stream, 0x0809, &bof)?;
        let tokens = [0x1e, 1, 0, 0x1e, 1, 0, 0x03];
        let mut formula = vec![0; 22 + tokens.len()];
        formula[6..14].copy_from_slice(&901_f64.to_le_bytes());
        formula[20..22].copy_from_slice(&(tokens.len() as u16).to_le_bytes());
        formula[22..].copy_from_slice(&tokens);
        write_record(&mut stream, 0x0006, &formula)?;
        write_record(&mut stream, 0x000a, &[])?;
        let mut input =
            cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))?;
        input.create_stream("/Workbook")?.write_all(&stream)?;
        input.flush()?;
        Ok(input.into_inner().into_inner())
    }

    #[test]
    fn calculation_mode_maps_biff_values_without_recalculating_during_conversion() {
        assert_eq!(parse_calc_mode(&[0, 0]).unwrap(), CalcMode::Manual);
        assert_eq!(parse_calc_mode(&[1, 0]).unwrap(), CalcMode::Automatic);
        assert_eq!(
            parse_calc_mode(&[2, 0]).unwrap(),
            CalcMode::AutomaticExceptTables
        );
        assert!(parse_calc_mode(&[3, 0]).is_err());
        assert!(parse_calc_mode(&[1]).is_err());
    }

    #[test]
    fn extended_route_recovers_values_when_an_invalid_tab_prevents_fidelity_save() -> Result<()> {
        use calamine::{Data, Reader, Xlsx};

        let source = calc_mode_fixture(Some(0))?;
        let mut compound = cfb::CompoundFile::open(Cursor::new(source))?;
        let mut workbook = Vec::new();
        compound
            .open_stream("/Workbook")?
            .read_to_end(&mut workbook)?;
        let offset = workbook
            .windows(6)
            .position(|window| window == b"\x04\0Data")
            .context("missing synthetic BoundSheet8 name")?;
        workbook[offset + 2..offset + 6].copy_from_slice(b"Da?a");
        compound.open_stream("/Workbook")?.write_all(&workbook)?;
        compound.flush()?;
        let source = compound.into_inner().into_inner();
        let input = Path::new("source.xls");
        let output = Path::new("output.xlsx");
        assert!(crate::convert(&source, input, output, false).is_err());
        assert!(crate::convert(&source, input, Path::new("output.xlsm"), true).is_err());
        let (bytes, notices) = crate::convert(&source, input, output, true)?;
        assert!(notices
            .iter()
            .any(|notice| notice.contains("已生成静态恢复副本")));
        assert!(notices
            .iter()
            .any(|notice| notice.contains("Da?a") && notice.contains("恢复表1")));
        let mut copy = Xlsx::new(Cursor::new(bytes))?;
        assert_eq!(copy.sheet_names(), ["恢复表1"]);
        assert_eq!(
            copy.worksheet_range("恢复表1")?.get_value((0, 0)),
            Some(&Data::Float(901.0))
        );
        assert!(copy.worksheet_formula("恢复表1")?.is_empty());
        Ok(())
    }

    #[test]
    fn extended_ignores_invalid_calculation_metadata_and_keeps_formulas() -> Result<()> {
        use calamine::{Data, Reader, Xlsx};

        let input = Path::new("source.xls");
        let output = Path::new("output.xlsx");
        let fixture = calc_mode_fixture(Some(3))?;
        assert!(crate::convert(&fixture, input, output, false).is_err());
        let (bytes, notices) = crate::convert(&fixture, input, output, true)?;
        assert!(notices
            .iter()
            .any(|notice| notice.contains("计算模式记录无效")));
        assert!(!notices.iter().any(|notice| notice.contains("静态恢复副本")));
        let mut copy = Xlsx::new(Cursor::new(bytes))?;
        assert_eq!(
            copy.worksheet_formula("Data")?
                .get_value((0, 0))
                .map(String::as_str),
            Some("1+1")
        );
        assert_eq!(
            copy.worksheet_range("Data")?.get_value((0, 0)),
            Some(&Data::Float(901.0))
        );
        Ok(())
    }

    #[test]
    fn extended_conversion_preserves_biff_calculation_policy_and_cached_formula_values(
    ) -> Result<()> {
        use zip::ZipArchive;

        for (source_mode, expected_mode) in [
            (Some(0), Some("manual")),
            (Some(1), None),
            (Some(2), Some("autoNoTable")),
            (None, None),
        ] {
            let source = calc_mode_fixture(source_mode)?;
            let (output, _) = crate::convert(
                &source,
                Path::new("source.xls"),
                Path::new("output.xlsx"),
                true,
            )?;
            let mut archive = ZipArchive::new(Cursor::new(output))?;
            let mut workbook_xml = String::new();
            archive
                .by_name("xl/workbook.xml")?
                .read_to_string(&mut workbook_xml)?;
            let workbook = roxmltree::Document::parse(&workbook_xml)?;
            let calculation = workbook.descendants().find(|node| {
                node.has_tag_name((
                    "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
                    "calcPr",
                ))
            });
            assert_eq!(
                calculation.and_then(|node| node.attribute("calcMode")),
                expected_mode,
                "source BIFF CalcMode {source_mode:?}"
            );
            assert!(
                calculation.is_some_and(|node| node.attribute("fullCalcOnLoad") == Some("1"))
                    || expected_mode == Some("manual")
            );
            let mut sheet_xml = String::new();
            archive
                .by_name("xl/worksheets/sheet1.xml")?
                .read_to_string(&mut sheet_xml)?;
            let sheet = roxmltree::Document::parse(&sheet_xml)?;
            let cell = sheet
                .descendants()
                .find(|node| {
                    node.has_tag_name((
                        "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
                        "c",
                    )) && node.attribute("r") == Some("A1")
                })
                .context("converted formula cell A1 missing")?;
            assert_eq!(
                cell.children()
                    .find(|node| node.has_tag_name((
                        "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
                        "f"
                    )))
                    .and_then(|node| node.text()),
                Some("1+1")
            );
            assert_eq!(
                cell.children()
                    .find(|node| node.has_tag_name((
                        "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
                        "v"
                    )))
                    .and_then(|node| node.text()),
                Some("901"),
                "conversion must retain the stored BIFF cache without evaluating the formula"
            );
        }
        Ok(())
    }

    #[test]
    fn extended_conversion_keeps_1904_epoch_and_original_date_serials() -> Result<()> {
        use calamine::{Data, Reader, Xlsx};

        let mut workbook = Vec::new();
        let mut bof = [0; 16];
        bof[..4].copy_from_slice(&[0, 6, 5, 0]);
        write_record(&mut workbook, 0x0809, &bof)?;
        write_fixture_formats(&mut workbook, 22)?; // Built-in date plus time.
        write_record(&mut workbook, 0x0022, &[1, 0])?;
        let sheet_offset = workbook.len() + 4;
        write_record(&mut workbook, 0x0085, b"\0\0\0\0\0\0\x04\0Data")?;
        write_record(&mut workbook, 0x000a, &[])?;
        let sheet_start = u32::try_from(workbook.len())?;
        workbook[sheet_offset..sheet_offset + 4].copy_from_slice(&sheet_start.to_le_bytes());
        bof[2] = 0x10;
        write_record(&mut workbook, 0x0809, &bof)?;
        let mut date = [0; 14];
        date[6..].copy_from_slice(&1.5_f64.to_le_bytes());
        write_record(&mut workbook, 0x0203, &date)?;
        let mut formula = [0; 27];
        formula[2] = 1;
        formula[6..14].copy_from_slice(&1.5_f64.to_le_bytes());
        formula[20] = 5;
        formula[22] = 0x24; // Absolute A1.
        write_record(&mut workbook, 0x0006, &formula)?;
        write_record(&mut workbook, 0x000a, &[])?;
        let mut input =
            cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))?;
        input.create_stream("/Workbook")?.write_all(&workbook)?;
        input.flush()?;
        let input = input.into_inner().into_inner();
        let source = Path::new("source.xls");
        let target = Path::new("copy.xlsx");
        assert!(crate::convert(&input, source, target, false)
            .unwrap_err()
            .to_string()
            .contains("1904 date system"));
        let (copy, _) = crate::convert(&input, source, target, true)?;
        let mut copy = Xlsx::new(Cursor::new(copy))?;
        assert!(copy.has_1904_epoch());
        let values = copy.worksheet_range("Data")?;
        for column in 0..2 {
            assert!(
                matches!(values.get_value((0, column)), Some(Data::DateTime(value)) if value.as_f64() == 1.5),
                "column {column}: {:?}",
                values.get_value((0, column))
            );
        }
        let formulas = copy.worksheet_formula("Data")?;
        assert_eq!(formulas.get_value((0, 1)).map(String::as_str), Some("$A$1"));
        Ok(())
    }

    #[test]
    fn extended_conversion_preserves_typed_caches_of_unsupported_formulas() -> Result<()> {
        use calamine::{CellErrorType, Data, Reader, Xlsx};
        use std::io::Read;

        let mut workbook = Vec::new();
        let mut bof = [0; 16];
        bof[..4].copy_from_slice(&[0, 6, 5, 0]);
        write_record(&mut workbook, 0x0809, &bof)?;
        write_fixture_formats(&mut workbook, 0)?;
        write_record(&mut workbook, 0x000d, &0u16.to_le_bytes())?; // Manual CalcMode.
        write_record(&mut workbook, 0x0018, &[0])?;
        let mut good_name = vec![0; 15];
        good_name[3] = 3;
        good_name[4] = 3;
        good_name.extend(b"Key\x1e\x01\0");
        write_record(&mut workbook, 0x0018, &good_name)?;
        let sheet_offset = workbook.len() + 4;
        write_record(&mut workbook, 0x0085, b"\0\0\0\0\0\0\x04\0Data")?;
        write_record(&mut workbook, 0x000a, &[])?;
        let sheet_start = u32::try_from(workbook.len())?;
        workbook[sheet_offset..sheet_offset + 4].copy_from_slice(&sheet_start.to_le_bytes());
        bof[2] = 0x10;
        write_record(&mut workbook, 0x0809, &bof)?;
        write_record(&mut workbook, 0x005e, &[0, 0])?;
        for (column, cache, tokens) in [
            (0, 99_f64.to_le_bytes(), &[0x1e, 42, 0][..]),
            (1, 17_f64.to_le_bytes(), &[0xff][..]),
            (2, [1, 0, 1, 0, 0, 0, 255, 255], &[0xff][..]),
            (3, [2, 0, 7, 0, 0, 0, 255, 255], &[0xff][..]),
            (4, [0, 0, 0, 0, 0, 0, 255, 255], &[0xff][..]),
        ] {
            let mut record = vec![0; 22];
            record[2] = column;
            record[6..14].copy_from_slice(&cache);
            record[20] = u8::try_from(tokens.len())?;
            record.extend(tokens);
            write_record(&mut workbook, 0x0006, &record)?;
        }
        write_record(&mut workbook, 0x0207, b"\x03\0\0abc")?;
        // F1 is missing its String. G1 has a String with a truncated payload.
        for col in [5, 6] {
            let mut formula = [0; 25];
            formula[2] = col;
            formula[12..14].fill(0xff);
            formula[20] = 3;
            formula[22..].copy_from_slice(&[0x1e, 42, 0]);
            write_record(&mut workbook, 0x0006, &formula)?;
        }
        write_record(&mut workbook, 0x0207, b"\x03\0\0a")?;
        for (column, index) in [(7, 1), (8, 2)] {
            let mut formula = [0; 27];
            formula[2] = column;
            formula[6..14].copy_from_slice(&78_f64.to_le_bytes());
            formula[20] = 5;
            formula[22] = 0x23;
            formula[23] = index;
            write_record(&mut workbook, 0x0006, &formula)?;
        }
        let mut extra = [0; 26];
        extra[2] = 9;
        extra[6..14].copy_from_slice(&79_f64.to_le_bytes());
        extra[20] = 3;
        extra[22..25].copy_from_slice(&[0x1e, 42, 0]);
        write_record(&mut workbook, 0x0006, &extra)?;
        let mut invalid_cache = extra[..25].to_vec();
        invalid_cache[2] = 10;
        invalid_cache[6..14].copy_from_slice(&[2, 0, 0x90, 0, 0, 0, 0xff, 0xff]);
        write_record(&mut workbook, 0x0006, &invalid_cache)?;
        invalid_cache[2] = 11;
        invalid_cache[6..14].copy_from_slice(&[0, 0, 0, 0, 0, 0, 0xff, 0xff]);
        write_record(&mut workbook, 0x0006, &invalid_cache)?;
        write_record(&mut workbook, 0x0207, &[1, 0, 1, 0, 0xd8])?; // Unpaired surrogate.
        write_record(&mut workbook, 0x00e5, &[1, 0])?; // Missing range payload.
        let mut merges = 3_u16.to_le_bytes().to_vec();
        for bounds in [[0_u16, 0, 0, 1], [1, 1, 0, 1], [1, 1, 1, 2]] {
            for field in bounds {
                merges.extend(field.to_le_bytes());
            }
        }
        write_record(&mut workbook, 0x00e5, &merges)?;
        for (column, value, is_error) in [(12, 2, 0), (13, 0x90, 1), (16, 1, 0), (17, 7, 1)] {
            write_record(
                &mut workbook,
                0x0205,
                &[0, 0, column, 0, 0, 0, value, is_error],
            )?;
        }
        for (column, value) in [(14, f64::NAN), (15, 80.0)] {
            let mut cell = [0; 14];
            cell[2] = column;
            cell[6..14].copy_from_slice(&value.to_le_bytes());
            write_record(&mut workbook, 0x0203, &cell)?;
        }
        write_record(&mut workbook, 0x000a, &[])?;
        let mut source =
            cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))?;
        source.create_stream("/Workbook")?.write_all(&workbook)?;
        source.flush()?;
        let source = source.into_inner().into_inner();

        let input = Path::new("source.xls");
        let output = Path::new("copy.xlsx");
        assert!(crate::convert(&source, input, output, false).is_err());
        let (copy, notices) = crate::convert(&source, input, output, true)?;
        assert!(notices.iter().any(|notice| notice.contains("结果可能过期")));
        assert!(notices
            .iter()
            .any(|notice| notice.contains("第 1 个 BIFF 定义名称未迁移")));
        for address in ["B1", "C1", "D1", "E1", "H1", "J1"] {
            assert!(notices
                .iter()
                .any(|notice| notice.contains(&format!("Data!{address} 的公式未迁移"))));
        }
        let mut archive = zip::ZipArchive::new(Cursor::new(copy.as_slice()))?;
        let mut xml = String::new();
        archive
            .by_name("xl/workbook.xml")?
            .read_to_string(&mut xml)?;
        let names = roxmltree::Document::parse(&xml)?;
        let calculation = names
            .root_element()
            .children()
            .find(|node| node.has_tag_name((crate::package::SHEET_NS, "calcPr")))
            .context("missing workbook calculation properties")?;
        assert_eq!(calculation.attribute("calcMode"), Some("manual"));
        assert_eq!(calculation.attribute("calcCompleted"), Some("0"));
        assert_eq!(
            names
                .descendants()
                .filter(|node| node.has_tag_name((crate::package::SHEET_NS, "definedName")))
                .filter_map(|node| node.attribute("name"))
                .collect::<Vec<_>>(),
            ["Key"]
        );
        xml.clear();
        archive
            .by_name("xl/worksheets/sheet1.xml")?
            .read_to_string(&mut xml)?;
        let xml = roxmltree::Document::parse(&xml)?;
        assert_eq!(
            xml.descendants()
                .filter(|node| node.has_tag_name((crate::package::SHEET_NS, "mergeCell")))
                .filter_map(|node| node.attribute("ref"))
                .collect::<Vec<_>>(),
            ["A2:B2"]
        );
        for expected in ["合并单元格记录", "Data!A1:B1 未合并", "Data!B2:C2 未合并"] {
            assert!(
                notices.iter().any(|notice| notice.contains(expected)),
                "{notices:?}"
            );
        }
        for address in ["F1", "G1", "K1", "L1"] {
            assert!(notices.iter().any(|notice| {
                notice.contains(&format!("Data!{address} 的公式缓存")) && notice.contains("留空")
            }));
            let cell = xml
                .descendants()
                .find(|node| {
                    node.has_tag_name((crate::package::SHEET_NS, "c"))
                        && node.attribute("r") == Some(address)
                })
                .unwrap();
            assert!(cell
                .children()
                .any(|node| node.has_tag_name((crate::package::SHEET_NS, "f"))));
            assert!(!cell
                .children()
                .any(|node| node.has_tag_name((crate::package::SHEET_NS, "v"))));
        }
        let mut copy = Xlsx::new(Cursor::new(copy.as_slice()))?;
        let formulas = copy.worksheet_formula("Data")?;
        assert_eq!(formulas.get_value((0, 0)).map(String::as_str), Some("42"));
        assert_eq!(formulas.get_value((0, 8)).map(String::as_str), Some("Key"));
        assert_eq!(formulas.used_cells().count(), 6);
        let values = copy.worksheet_range("Data")?;
        for (column, address) in [(12, "M1"), (13, "N1"), (14, "O1")] {
            assert!(notices
                .iter()
                .any(|notice| notice.contains(&format!("Data!{address} 的值无效"))));
            assert!(values
                .get_value((0, column))
                .is_none_or(|value| *value == Data::Empty));
        }
        for (column, value) in [
            (0, Data::Float(99.0)),
            (1, Data::Float(17.0)),
            (2, Data::Bool(true)),
            (3, Data::Error(CellErrorType::Div0)),
            (4, Data::String("abc".to_owned())),
            (7, Data::Float(78.0)),
            (9, Data::Float(79.0)),
            (15, Data::Float(80.0)),
            (16, Data::Bool(true)),
            (17, Data::Error(CellErrorType::Div0)),
        ] {
            assert_eq!(values.get_value((0, column)), Some(&value));
        }
        Ok(())
    }

    #[test]
    fn extended_conversion_keeps_values_and_supported_interaction_when_metadata_is_omitted(
    ) -> Result<()> {
        use calamine::{Data, Reader, Xlsx};
        use std::io::Read;

        let mut workbook = Vec::new();
        let mut bof = [0; 16];
        bof[..4].copy_from_slice(&[0, 6, 5, 0]);
        write_record(&mut workbook, 0x0809, &bof)?;
        write_fixture_formats(&mut workbook, 0)?;
        let sheet_offset = workbook.len() + 4;
        write_record(&mut workbook, 0x0085, b"\0\0\0\0\0\0\x04\0Data")?;
        write_record(&mut workbook, 0x000a, &[])?;
        let sheet_start = u32::try_from(workbook.len())?;
        workbook[sheet_offset..sheet_offset + 4].copy_from_slice(&sheet_start.to_le_bytes());
        bof[2] = 0x10;
        write_record(&mut workbook, 0x0809, &bof)?;
        let mut cell = [0; 14];
        cell[6..].copy_from_slice(&42_f64.to_le_bytes());
        write_record(&mut workbook, 0x0203, &cell)?;
        write_record(&mut workbook, 0x087a, &[0; 12])?; // CF12 without a group.
        let mut validation_header = [0; 18];
        validation_header[10..14].fill(0xff);
        validation_header[14] = 2;
        write_record(&mut workbook, 0x01b2, &validation_header)?;
        write_record(&mut workbook, 0x01be, &[0; 4])?;
        write_record(&mut workbook, 0x003c, &[0])?;
        let mut valid_rule = vec![0; 24]; // Any value, no messages or formulas.
        valid_rule.extend([1, 0, 0, 0, 0, 0, 0, 0, 0, 0]); // One range, A1.
        write_record(&mut workbook, 0x01be, &valid_rule)?;
        write_record(&mut workbook, 0x01b8, &[0; 8])?;
        let mut hyperlink = vec![0; 8];
        hyperlink.extend(b"\xd0\xc9\xea\x79\xf9\xba\xce\x11\x8c\x82\x00\xaa\x00\x4b\xa9\x0b");
        hyperlink.extend([2, 0, 0, 0, 8, 0, 0, 0]); // Version 2, internal link.
        hyperlink.extend(8_u32.to_le_bytes());
        for unit in "Data!A1\0".encode_utf16() {
            hyperlink.extend(unit.to_le_bytes());
        }
        write_record(&mut workbook, 0x01b8, &hyperlink)?;
        write_record(&mut workbook, 0x0800, &[0, 8, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0])?;
        write_record(&mut workbook, 0x0012, &[1, 0])?; // Protect the worksheet.
        let mut edit_range = vec![0; 27];
        edit_range[..2].copy_from_slice(&0x0868_u16.to_le_bytes());
        edit_range[12] = 2;
        edit_range[19] = 1;
        edit_range.extend([0, 0, 0, 0, 1, 0, 1, 0]); // B1 only.
        edit_range.extend(0_u32.to_le_bytes());
        edit_range.extend(0x9021_u32.to_le_bytes());
        edit_range.extend(b"\x06\0\0Area_B");
        write_record(&mut workbook, 0x0868, &edit_range)?;
        edit_range[31] = 2;
        edit_range[33] = 2;
        *edit_range.last_mut().unwrap() = b'C';
        write_record(&mut workbook, 0x0868, &edit_range)?;
        write_record(&mut workbook, 0x0812, &[0; 12])?;
        write_record(&mut workbook, 0x0872, &[0; 12])?; // Unsupported table header.
        let mut table = vec![0; 99];
        table[..2].copy_from_slice(&0x0872_u16.to_le_bytes());
        table[12] = 5;
        table[19] = 1;
        table[29] = 1; // B1:B2.
        table[31] = 1;
        table[33] = 1;
        table[39] = 7; // Table ID.
        table[43] = 1; // One header row.
        table[55] = 64;
        table.extend(b"\x06\0\0Items_\x01\0");
        let mut column = [0; 36];
        column[0] = 1;
        column[20..24].fill(0xff);
        column[32..36].fill(0xff);
        table.extend(column);
        table.extend(b"\x05\0\0Units\x05\0\0Units");
        write_record(&mut workbook, 0x0872, &table)?;
        table[31] = 2; // C1:C2 has no matching column caption in C1.
        table[33] = 2;
        table[39] = 8;
        table[102..108].copy_from_slice(b"Other_");
        write_record(&mut workbook, 0x0872, &table)?;
        write_record(&mut workbook, 0x0204, b"\0\0\x01\0\0\0\x05\0\0Units")?;
        cell[0] = 1;
        cell[2] = 1;
        write_record(&mut workbook, 0x0203, &cell)?;
        write_record(&mut workbook, 0x009d, &[])?;
        // A full-width break before row 5 plus a partial break before row 11.
        write_record(
            &mut workbook,
            0x001b,
            &[2, 0, 4, 0, 0, 0, 255, 0, 10, 0, 1, 0, 3, 0],
        )?;
        write_record(&mut workbook, 0x001a, &[1, 0, 4, 0, 0, 0, 255, 255])?;
        write_record(&mut workbook, 0x0014, b"\x04\0\0&C&P")?;
        let mut header_footer = vec![0; 38];
        header_footer[..2].copy_from_slice(&0x089c_u16.to_le_bytes());
        header_footer[28] = 11; // Different first and even pages, align margins, no scaling.
        for (index, text) in [(0, "&L页&G &&G"), (3, "&RFirst")] {
            let chars = text.encode_utf16().collect::<Vec<_>>();
            let count = u16::try_from(chars.len())?.to_le_bytes();
            header_footer[30 + 2 * index..32 + 2 * index].copy_from_slice(&count);
            header_footer.extend(count);
            header_footer.push(1);
            header_footer.extend(chars.into_iter().flat_map(u16::to_le_bytes));
        }
        write_record(&mut workbook, 0x089c, &header_footer)?;
        let mut tab_color = [0; 40];
        tab_color[..2].copy_from_slice(&0x0862_u16.to_le_bytes());
        tab_color[12] = 40;
        tab_color[16] = 8;
        tab_color[20] = 8;
        tab_color[24] = 2; // RGB overrides the matching fallback palette entry.
        tab_color[28..32].copy_from_slice(&[0x12, 0x34, 0x56, 0]);
        tab_color[32..].copy_from_slice(&0.25_f64.to_le_bytes());
        write_record(&mut workbook, 0x0862, &tab_color)?;
        // A distinct whole-width page break inside a custom view is not a sheet setting.
        write_record(&mut workbook, 0x01aa, &[])?;
        write_record(&mut workbook, 0x001b, &[1, 0, 12, 0, 0, 0, 255, 0])?;
        write_record(&mut workbook, 0x01ab, &[])?;
        write_record(&mut workbook, 0x000a, &[])?;
        let mut source =
            cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))?;
        source.create_stream("/Workbook")?.write_all(&workbook)?;
        source.flush()?;
        let source = source.into_inner().into_inner();

        let input = Path::new("source.xls");
        let output = Path::new("copy.xlsx");
        let (copy, notices) = crate::convert(&source, input, output, true)?;
        assert!(notices.iter().any(|notice| {
            notice.contains("工作表「Data」的条件格式未迁移") && notice.contains("CF12 outside")
        }));
        for expected in [
            "跨 BIFF 记录的数据验证",
            "实际保留 1 条",
            "truncated HLink",
            "找不到对应超链接",
            "不支持跨 BIFF 记录的可编辑区域",
            "Excel 表格（BIFF 记录",
            "Excel 表格「Other_」未迁移",
            "工作表自动筛选未迁移",
            "局部或无效分页",
            "自定义视图的手工行分页符",
            "扩展页眉页脚省略 1 个图片占位",
        ] {
            assert!(
                notices.iter().any(|notice| notice.contains(expected)),
                "{notices:?}"
            );
        }
        let mut archive = zip::ZipArchive::new(Cursor::new(&copy))?;
        let mut worksheet = String::new();
        archive
            .by_name("xl/worksheets/sheet1.xml")?
            .read_to_string(&mut worksheet)?;
        assert!(worksheet.contains("<dataValidations count=\"1\""));
        assert!(worksheet.contains("location=\"Data!A1\""));
        assert!(!worksheet.contains("tooltip="));
        let xml = roxmltree::Document::parse(&worksheet)?;
        let tab = xml
            .descendants()
            .find(|node| node.has_tag_name((crate::package::SHEET_NS, "tabColor")))
            .context("missing worksheet tab color")?;
        assert_eq!(tab.attribute("rgb"), Some("FF123456"));
        assert_eq!(tab.attribute("tint"), Some("0.25"));
        assert!(xml.descendants().any(|node| {
            node.has_tag_name((crate::package::SHEET_NS, "sheetProtection"))
                && node.attribute("sheet") == Some("1")
        }));
        let ranges = xml
            .descendants()
            .filter(|node| node.has_tag_name((crate::package::SHEET_NS, "protectedRange")))
            .map(|node| (node.attribute("name"), node.attribute("sqref")))
            .collect::<Vec<_>>();
        assert_eq!(ranges, [(Some("Area_B"), Some("B1"))]);
        for kind in ["rowBreaks", "colBreaks"] {
            let breaks = xml
                .descendants()
                .find(|node| node.has_tag_name((crate::package::SHEET_NS, kind)))
                .context("missing manual page break list")?;
            let ids = breaks
                .children()
                .filter(|node| node.has_tag_name((crate::package::SHEET_NS, "brk")))
                .filter_map(|node| node.attribute("id"))
                .collect::<Vec<_>>();
            assert_eq!(ids, ["4"]);
        }
        let header = xml
            .descendants()
            .find(|node| node.has_tag_name((crate::package::SHEET_NS, "headerFooter")))
            .context("missing header/footer settings")?;
        for (key, value) in [
            ("differentOddEven", "1"),
            ("differentFirst", "1"),
            ("scaleWithDoc", "0"),
            ("alignWithMargins", "1"),
        ] {
            assert_eq!(header.attribute(key), Some(value));
        }
        for (name, text) in [
            ("oddHeader", Some("&C&P")),
            ("evenHeader", Some("&L页 &&G")),
            ("firstHeader", None),
            ("firstFooter", Some("&RFirst")),
        ] {
            let child = header
                .children()
                .find(|node| node.has_tag_name((crate::package::SHEET_NS, name)))
                .with_context(|| format!("missing {name}"))?;
            assert_eq!(child.text(), text);
        }
        let mut table_xml = String::new();
        archive
            .by_name("xl/tables/table1.xml")?
            .read_to_string(&mut table_xml)?;
        assert!(table_xml.contains("displayName=\"Items_\""));
        assert!(table_xml.contains("ref=\"B1:B2\""));
        assert!(archive.by_name("xl/tables/table2.xml").is_err());
        let mut copy = Xlsx::new(Cursor::new(copy.as_slice()))?;
        assert_eq!(copy.sheet_names(), ["Data"]);
        assert_eq!(
            copy.worksheet_range("Data")?.get_value((0, 0)),
            Some(&Data::Float(42.0))
        );
        assert_eq!(
            copy.worksheet_range("Data")?.get_value((1, 1)),
            Some(&Data::Float(42.0))
        );

        let (_, legacy_notices) = crate::convert(&source, input, output, false)?;
        assert!(legacy_notices
            .iter()
            .any(|notice| notice == "条件格式未迁移"));
        assert!(!legacy_notices
            .iter()
            .any(|notice| notice.contains("CF12 outside")));
        Ok(())
    }

    #[test]
    fn output_extension_checks_biff8_and_uses_xlsm_for_either_vba_marker() -> Result<()> {
        let container =
            || cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()));
        let mut mislabeled = container()?;
        mislabeled
            .create_stream("/WordDocument")?
            .write_all(b"document")?;
        assert!(
            format!("{:#}", output_extension(&mut mislabeled).unwrap_err())
                .contains("Workbook stream")
        );

        for (marker, storage, sheet_type, expected) in [
            (false, false, 0, "xlsx"),
            (true, true, 0, "xlsm"),
            (true, false, 0, "xlsm"),
            (false, true, 0, "xlsm"),
            (false, false, 6, "xlsm"),
        ] {
            let mut cfb = container()?;
            if storage {
                cfb.create_storage(vba::XLS_STORAGE)?;
            }
            let mut workbook = Vec::new();
            write_record(&mut workbook, 0x0809, &[0, 6, 5, 0, 0, 0, 0, 0])?;
            if marker {
                write_record(&mut workbook, 0x00d3, &[])?;
            }
            write_record(
                &mut workbook,
                0x0085,
                &[0, 0, 0, 0, 0, sheet_type, 1, 0, b'S'],
            )?;
            write_record(&mut workbook, 0x000a, &[])?;
            cfb.create_stream("/Workbook")?.write_all(&workbook)?;
            assert_eq!(output_extension(&mut cfb)?, expected);
        }
        Ok(())
    }

    #[test]
    fn signature_carriers_do_not_change_automatic_target_format() -> Result<()> {
        for (document_signature, has_vba) in [
            (Some("/_signatures"), false),
            (Some("/_xmlsignatures"), false),
            (None, true),
        ] {
            let mut container =
                cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))?;
            let mut workbook = Vec::new();
            write_record(&mut workbook, 0x0809, &[0, 6, 5, 0, 0, 0, 0, 0])?;
            if has_vba {
                write_record(&mut workbook, 0x00d3, &[])?;
                container.create_storage(vba::XLS_STORAGE)?;
                container
                    .create_stream("/_VBA_PROJECT_CUR/DigitalSignature")?
                    .write_all(b"signature marker")?;
            }
            write_record(&mut workbook, 0x0085, &[0, 0, 0, 0, 0, 0, 1, 0, b'S'])?;
            write_record(&mut workbook, 0x000a, &[])?;
            container.create_stream("/Workbook")?.write_all(&workbook)?;
            if document_signature == Some("/_signatures") {
                container
                    .create_stream("/_signatures")?
                    .write_all(b"signature marker")?;
            } else if let Some(path) = document_signature {
                container.create_storage(path)?;
            }
            container.flush()?;
            let data = container.into_inner().into_inner();
            let mut input = cfb::CompoundFile::open(Cursor::new(data.as_slice()))?;
            assert_eq!(
                output_extension(&mut input)?,
                if has_vba { "xlsm" } else { "xlsx" }
            );
            assert!(input.is_stream("/Workbook"));
        }
        Ok(())
    }

    #[test]
    fn shared_references_wrap_in_biff8_before_writing_a1() {
        assert_eq!(
            resolve_relative((0, 0), u16::MAX, 0xffff).unwrap(),
            (u16::MAX, 0xc0ff)
        );
        assert_eq!(
            resolve_relative((65535, 255), 1, 0xc001).unwrap(),
            (0, 0xc000)
        );
        assert!(resolve_relative((0, 0), 0, 0x4100).is_err());
    }
}
