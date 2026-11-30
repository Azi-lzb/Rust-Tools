use super::biff_names::DefinedName;
use super::hyperlinks;
use super::layout::Layout;
use super::ooxml_links::PackageLinks;
use super::phonetics::PackagePhonetics;
use super::pictures::{self, ExistingDrawing, MediaStore, PicturePackage};
use super::protection::{self, WorkbookProtection};
use anyhow::{bail, ensure, Context, Result};
use calamine::{CellErrorType, Data};
use roxmltree::{Document, Node};
use rust_xlsxwriter::ChartAxisDateUnitType;
use std::collections::{btree_map::Entry, BTreeMap, BTreeSet};
use std::io::{Cursor, Read, Seek, Write};
use zip::{write::SimpleFileOptions, CompressionMethod, ZipArchive, ZipWriter};

pub const SHEET_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const CHART_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";

fn insert_dxfs(xml: &mut String, dxfs: &[&str]) -> Result<()> {
    let doc = Document::parse(xml)?;
    let root = doc.root_element();
    ensure!(
        root.has_tag_name((SHEET_NS, "styleSheet")),
        "invalid styles part"
    );
    let mut lists = root
        .children()
        .filter(|node| node.has_tag_name((SHEET_NS, "dxfs")));
    let span = if let Some(list) = lists.next() {
        ensure!(
            lists.next().is_none()
                && list.attribute("count") == Some("0")
                && !list.children().any(|node| node.is_element()),
            "unexpected differential formats already present in generated styles"
        );
        list.range()
    } else {
        let at = root
            .children()
            .find(|node| {
                node.tag_name().namespace() == Some(SHEET_NS)
                    && matches!(node.tag_name().name(), "tableStyles" | "colors" | "extLst")
            })
            .map(|node| node.range().start)
            .or_else(|| xml.rfind("</styleSheet>"))
            .context("missing differential-format insertion point")?;
        at..at
    };
    xml.replace_range(
        span,
        &format!(r#"<dxfs count="{}">{}</dxfs>"#, dxfs.len(), dxfs.concat()),
    );
    Ok(())
}

fn insert_date_base(xml: &mut String, base: ChartAxisDateUnitType) -> Result<()> {
    let document = Document::parse(xml)?;
    let mut axes = document.descendants().filter(|node| {
        node.has_tag_name((CHART_NS, "dateAx"))
            && node
                .parent_element()
                .is_some_and(|parent| parent.has_tag_name((CHART_NS, "plotArea")))
    });
    let axis = axes.next().context("missing chart date axis")?;
    ensure!(axes.next().is_none(), "ambiguous chart date axis");
    ensure!(
        !axis
            .children()
            .any(|node| node.has_tag_name((CHART_NS, "baseTimeUnit"))),
        "chart date axis already has a base time unit"
    );
    let end = axis.range().end;
    let close = "</c:dateAx>";
    ensure!(
        xml[..end].ends_with(close),
        "unexpected generated chart date-axis prefix"
    );
    let position = axis
        .children()
        .find(|node| {
            node.tag_name().namespace() == Some(CHART_NS)
                && matches!(
                    node.tag_name().name(),
                    "majorUnit" | "majorTimeUnit" | "minorUnit" | "minorTimeUnit" | "extLst"
                )
        })
        .map_or(end - close.len(), |node| node.range().start);
    xml.insert_str(position, &format!(r#"<c:baseTimeUnit val="{base}"/>"#));
    Ok(())
}

pub enum Cache {
    Number(String),
    Boolean(bool),
    Text(String),
    Error(String),
}

impl Cache {
    pub fn from_xls(value: &Data) -> Result<Self> {
        Ok(match value {
            Data::Int(value) => Self::Number(value.to_string()),
            Data::Float(value) => Self::Number(super::finite(*value)?.to_string()),
            Data::DateTime(value) => Self::Number(super::finite(value.as_f64())?.to_string()),
            Data::Bool(value) => Self::Boolean(*value),
            Data::String(value) => Self::Text(value.clone()),
            Data::Error(value) => Self::Error(error_token(value)),
            _ => bail!("formula has no reliably decoded cache"),
        })
    }

    pub(super) fn render(&self) -> Result<(&'static str, String)> {
        Ok(match self {
            Self::Number(value) => ("n", value.clone()),
            Self::Boolean(value) => ("b", if *value { "1" } else { "0" }.to_owned()),
            Self::Text(value) => ("str", escape_text(value)?),
            Self::Error(value) => ("e", escape_text(value)?),
        })
    }
}

pub fn error_token(value: &CellErrorType) -> String {
    match value {
        CellErrorType::GettingData => "#GETTING_DATA".to_owned(),
        other => other.to_string(),
    }
}

pub enum CellPatch {
    Formula {
        text: String,
        cache: Option<Cache>,
    },
    ChartFormula {
        text: String,
        cache: Cache,
    },
    GroupResult {
        definition: Option<String>,
        cache: Option<Cache>,
    },
    Error(String),
    EmptyString,
    Blank,
}

pub type Patches = BTreeMap<String, BTreeMap<String, CellPatch>>;

pub(super) fn group_formula_xml(
    group: &crate::formula_groups::Group,
    array_text: Option<&str>,
) -> Result<String> {
    use crate::formula_groups::GroupKind;
    let range = group.range.address();
    Ok(match &group.kind {
        GroupKind::Array { .. } => format!(
            r#"<f t="array" ref="{range}">{}</f>"#,
            escape_text(array_text.context("missing array formula text")?)?
        ),
        GroupKind::Table {
            row_input,
            first,
            second,
        } => {
            let two_inputs = u8::from(second.is_some());
            let row_input = u8::from(*row_input);
            let second = second
                .as_ref()
                .map_or_else(String::new, |cell| format!(r#" r2="{cell}""#));
            // Excel SaveAs marks one-input data tables for recalculation.
            let recalc = if two_inputs == 0 { r#" ca="1""# } else { "" };
            format!(
                r#"<f t="dataTable" ref="{range}" dt2D="{two_inputs}" dtr="{row_input}" r1="{first}"{second}{recalc}/>"#
            )
        }
    })
}

pub fn patch(
    bytes: &[u8],
    mut patches: Patches,
    names: &[DefinedName],
    function_groups: &[String],
    links: &PackageLinks,
    layouts: &[super::biff::Sheet],
    macro_enabled: bool,
    vba_project: Option<&[u8]>,
    protection: &WorkbookProtection,
    media_store: &MediaStore,
    first_tab: Option<usize>,
    date_1904: bool,
    style_xml: &crate::style_ext::OOXMLStyles,
    mut pivots: crate::pivot_cache::PivotParts,
    omitted: &mut Vec<String>,
) -> Result<Vec<u8>> {
    let external = !links.parts.is_empty();
    let has_pivots = !pivots.is_empty();
    let has_pivot_formats = pivots.has_custom_data_formats();
    let calculation_pending = layouts
        .iter()
        .any(|sheet| sheet.formulas.needs_recalculation);
    let mut chart_string_inputs = patches
        .values()
        .flat_map(|cells| cells.values())
        .filter(|patch| {
            matches!(
                patch,
                CellPatch::ChartFormula {
                    cache: Cache::Text(_),
                    ..
                }
            )
        })
        .count();
    let workbook_protection = protection.xml()?;
    let file_sharing = protection.file_sharing_xml()?;
    let has_notes = layouts.iter().any(|sheet| !sheet.layout.notes.is_empty());
    let has_phonetics = layouts
        .iter()
        .any(|sheet| !sheet.layout.phonetics.is_empty());
    let mut geometry = BTreeMap::new();
    let mut sheet_relationships = BTreeMap::new();
    sheet_relationships.append(&mut pivots.sheet_relationships);
    let mut table_metadata = BTreeMap::new();
    let mut dxfs = Vec::new();
    for (index, sheet) in layouts.iter().enumerate() {
        let layout = &sheet.layout;
        let first_dxf = dxfs.len();
        dxfs.extend(layout.conditional_formats.dxfs());
        for table in layout
            .tables
            .iter()
            .filter(|table| table.has_package_metadata())
        {
            ensure!(
                table_metadata.insert(table.name.as_str(), table).is_none(),
                "duplicate table name in worksheet metadata"
            );
        }
        let sheet_protection = layout
            .protection
            .xml(protection)
            .with_context(|| format!("worksheet {}", sheet.name))?;
        if let Some(relationships) = layout.hyperlinks.relationships()? {
            sheet_relationships
                .entry(format!("xl/worksheets/_rels/sheet{}.xml.rels", index + 1))
                .or_default()
                .push_str(&relationships);
        }
        if !layout.widths.is_empty()
            || (layout.exact_row_heights && !layout.rows.is_empty())
            || layout.omit_default_page_setup
            || layout.default_width.is_some()
            || layout.hide_zero_values
            || !layout.hyperlinks.is_empty()
            || !layout.validations.is_empty()
            || layout.extended_header_footer.is_some()
            || layout.tab_color.is_some()
            || !layout.conditional_formats.is_empty()
            || sheet_protection.is_some()
            || !layout.pictures.is_empty()
            || !layout.auto_filter.is_empty()
            || layout.tables.iter().any(|table| table.filter_active)
        {
            geometry.insert(
                format!("xl/worksheets/sheet{}.xml", index + 1),
                (layout, sheet_protection, first_dxf),
            );
        }
    }
    let mut chart_date_bases = BTreeMap::new();
    if layouts
        .iter()
        .any(|sheet| sheet.layout.charts.has_fixed_date_base())
    {
        let mut number = 0;
        for sheet in layouts {
            for base in sheet.layout.charts.date_bases(&sheet.layout)? {
                number += 1;
                if let Some(base) = base {
                    chart_date_bases.insert(format!("xl/charts/chart{number}.xml"), base);
                }
            }
        }
    }
    let mut chart_drawings = BTreeMap::new();
    let mut first_chart = 1;
    for (sheet, item) in layouts.iter().enumerate() {
        let layout = &item.layout;
        let chart_count = layout.charts.len();
        if chart_count != 0 {
            let identities = layout.charts.drawing_identities(layout)?;
            chart_drawings.insert(sheet, (first_chart, identities));
        }
        first_chart += chart_count;
    }
    if patches.is_empty()
        && names.is_empty()
        && !external
        && function_groups.is_empty()
        && geometry.is_empty()
        && !macro_enabled
        && workbook_protection.is_none()
        && file_sharing.is_none()
        && first_tab.is_none()
        && !date_1904
        && !calculation_pending
        && !style_xml.needs_style_patch()
        && !style_xml.has_theme()
        && table_metadata.is_empty()
        && !has_notes
        && !has_phonetics
        && chart_date_bases.is_empty()
        && chart_drawings.is_empty()
        && !has_pivots
    {
        return Ok(bytes.to_vec());
    }
    let mut original = ZipArchive::new(Cursor::new(bytes))?;
    let mut phonetics = match PackagePhonetics::prepare(layouts, &mut original, omitted) {
        Ok(package) => package,
        Err(error) => {
            omitted.push(format!("注音未迁移，保留基础文字和样式：{error:#}"));
            PackagePhonetics::default()
        }
    };
    let mut pictures = PicturePackage::default();
    let mut note_parts = BTreeMap::new();
    let mut rich_note_parts = BTreeMap::new();
    let mut ambiguous_rich_note_parts = BTreeSet::new();
    for (index, sheet) in layouts.iter().enumerate() {
        let layout = &sheet.layout;
        let existing = chart_drawings
            .remove(&index)
            .map(|(first_chart, order)| {
                ExistingDrawing::read(&mut original, index + 1, first_chart, order)
                    .with_context(|| format!("worksheet {} chart drawing", sheet.name))
            })
            .transpose()?;
        if !layout.pictures.is_empty() || existing.is_some() {
            if let Some(relationship) = pictures
                .add_sheet(index + 1, layout, media_store, existing)
                .with_context(|| format!("worksheet {} pictures", sheet.name))?
            {
                sheet_relationships
                    .entry(format!("xl/worksheets/_rels/sheet{}.xml.rels", index + 1))
                    .or_default()
                    .push_str(&relationship);
            }
        }
        if !sheet.layout.notes.is_empty() {
            let rels = format!("xl/worksheets/_rels/sheet{}.xml.rels", index + 1);
            let mut xml = String::new();
            original.by_name(&rels)?.read_to_string(&mut xml)?;
            let vml = note_vml_path(&xml)?;
            ensure!(
                note_parts
                    .insert(vml, (&sheet.layout.notes, &sheet.layout))
                    .is_none(),
                "multiple worksheets reference one VML note part"
            );
            if sheet.layout.notes.has_rich_text() {
                match note_comments_path(&xml) {
                    Ok(comments) if !ambiguous_rich_note_parts.contains(&comments) => {
                        match rich_note_parts.entry(comments) {
                            Entry::Vacant(entry) => {
                                entry.insert((sheet.name.as_str(), &sheet.layout.notes));
                            }
                            Entry::Occupied(entry) => {
                                let (comments, _) = entry.remove_entry();
                                omitted.push(format!(
                                    "多个工作表指向批注部件 {comments}，已保留原有批注部件"
                                ));
                                ambiguous_rich_note_parts.insert(comments);
                            }
                        }
                    }
                    Ok(_) => {}
                    Err(error) => omitted.push(format!(
                        "工作表「{}」的批注字符格式未迁移，已保留写入器生成的批注部件：{error:#}",
                        sheet.name
                    )),
                }
            }
        }
    }
    let mut output = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    let mut workbook_seen = false;
    let mut link_parts_seen = 0;
    let mut vba_metadata_seen = 0;
    let mut picture_content_types_seen = false;
    let mut pivot_metadata_seen = 0;
    let mut styles_seen = false;
    for index in 0..original.len() {
        let mut part = original.by_index(index)?;
        ensure!(
            !pictures.xml_parts.contains_key(part.name())
                && !pictures.media_parts.contains_key(part.name())
                && !pivots.parts.contains_key(part.name()),
            "picture output part conflicts with existing workbook part: {}",
            part.name()
        );
        let cells = patches.remove(part.name());
        let layout = geometry.remove(part.name());
        let phonetic_sheet = phonetics.sheets.remove(part.name());
        if cells.is_some() || layout.is_some() || phonetic_sheet.is_some() {
            let mut xml = String::new();
            part.read_to_string(&mut xml)?;
            if let Some(cells) = cells {
                xml = patch_sheet(&xml, cells).with_context(|| part.name().to_owned())?;
            }
            if let Some((layout, sheet_protection, first_dxf)) = layout {
                xml = patch_geometry(&xml, layout).with_context(|| part.name().to_owned())?;
                if let Some(color) = &layout.tab_color {
                    insert_tab_color(&mut xml, color).with_context(|| part.name().to_owned())?;
                }
                if let Some(header_footer) = &layout.extended_header_footer {
                    header_footer
                        .insert_xml(&mut xml)
                        .with_context(|| part.name().to_owned())?;
                }
                layout
                    .hyperlinks
                    .insert_xml(&mut xml)
                    .with_context(|| part.name().to_owned())?;
                layout
                    .validations
                    .insert_xml(&mut xml)
                    .with_context(|| part.name().to_owned())?;
                layout
                    .conditional_formats
                    .insert_xml(&mut xml, first_dxf)
                    .with_context(|| part.name().to_owned())?;
                if let Some(markup) = sheet_protection {
                    let input = Document::parse(&xml)?;
                    // In the writer's output, the first node after the protection
                    // slot may be merges, hyperlinks, or the page margins.
                    let root = input.root_element();
                    let next = root
                        .children()
                        .skip_while(|node| !node.has_tag_name((SHEET_NS, "sheetData")))
                        .skip(1)
                        .find(|node| node.is_element())
                        .context("missing worksheet record after sheetData")?;
                    let offset = next.range().start;
                    xml.insert_str(offset, &markup);
                    Document::parse(&xml).context("validate sheet protection insertion")?;
                }
                layout
                    .auto_filter
                    .insert_xml(&mut xml)
                    .with_context(|| part.name().to_owned())?;
                if layout.auto_filter.is_active()
                    || layout.tables.iter().any(|table| table.filter_active)
                {
                    crate::auto_filter::set_filter_mode(&mut xml)?;
                }
                if !layout.pictures.is_empty() && layout.charts.is_empty() {
                    pictures::insert_sheet_drawing(&mut xml)?;
                }
            }
            if let Some(phonetic_sheet) = phonetic_sheet {
                if let Err(error) = phonetic_sheet.patch_xml(&mut xml) {
                    omitted.push(format!(
                        "{} 的注音未迁移，保留基础文字：{error:#}",
                        part.name()
                    ));
                }
            }
            output.start_file(part.name(), options)?;
            output.write_all(xml.as_bytes())?;
        } else if style_xml.has_theme() && part.name() == "xl/theme/theme1.xml" {
            output.start_file(part.name(), options)?;
            output.write_all(
                style_xml
                    .theme
                    .as_deref()
                    .context("missing style theme")?
                    .as_bytes(),
            )?;
        } else if (!dxfs.is_empty()
            || has_pivot_formats
            || style_xml.needs_style_patch()
            || phonetics.has_fonts())
            && part.name() == "xl/styles.xml"
        {
            ensure!(!styles_seen, "duplicate generated styles part");
            let mut xml = String::new();
            part.read_to_string(&mut xml)?;
            if style_xml.needs_style_patch() {
                style_xml.style_xml(&mut xml)?;
            }
            if !dxfs.is_empty() {
                insert_dxfs(&mut xml, &dxfs)?;
            }
            if has_pivot_formats {
                pivots.bind_data_formats(&mut xml)?;
            }
            phonetics.patch_styles(&mut xml)?;
            output.start_file(part.name(), options)?;
            output.write_all(xml.as_bytes())?;
            styles_seen = true;
        } else if !table_metadata.is_empty()
            && part.name().starts_with("xl/tables/table")
            && part.name().ends_with(".xml")
        {
            let mut xml = String::new();
            part.read_to_string(&mut xml)?;
            let document = Document::parse(&xml)?;
            let root = document.root_element();
            ensure!(
                root.has_tag_name((SHEET_NS, "table")),
                "unexpected generated table part"
            );
            let name = root
                .attribute("displayName")
                .context("generated Excel table has no name")?;
            if let Some(table) = table_metadata.remove(name) {
                table
                    .patch_xml(&mut xml)
                    .with_context(|| part.name().to_owned())?;
            }
            output.start_file(part.name(), options)?;
            output.write_all(xml.as_bytes())?;
        } else if part.name() == "xl/sharedStrings.xml"
            && (chart_string_inputs != 0 || phonetics.has_strings())
        {
            let mut xml = String::new();
            part.read_to_string(&mut xml)?;
            let document = Document::parse(&xml)?;
            if let Some(count) = document
                .root_element()
                .attribute_node("count")
                .filter(|_| chart_string_inputs != 0)
            {
                let actual = count
                    .value()
                    .parse::<usize>()?
                    .checked_sub(chart_string_inputs)
                    .context("shared string count is smaller than the chart cache stand-ins")?;
                let range = count.range_value();
                xml.replace_range(range, &actual.to_string());
            }
            chart_string_inputs = 0;
            phonetics.patch_strings(&mut xml)?;
            output.start_file(part.name(), options)?;
            output.write_all(xml.as_bytes())?;
        } else if chart_date_bases.contains_key(part.name())
            || date_1904
                && part.name().starts_with("xl/charts/chart")
                && part.name().ends_with(".xml")
        {
            let mut xml = String::new();
            part.read_to_string(&mut xml)?;
            if let Some(base) = chart_date_bases.remove(part.name()) {
                insert_date_base(&mut xml, base).with_context(|| part.name().to_owned())?;
            }
            if date_1904 {
                set_chart_1904_date_system(&mut xml).with_context(|| part.name().to_owned())?;
            }
            output.start_file(part.name(), options)?;
            output.write_all(xml.as_bytes())?;
        } else if let Some(xml) = pictures.replaced_parts.remove(part.name()) {
            output.start_file(part.name(), options)?;
            output.write_all(xml.as_bytes())?;
        } else if let Some((notes, layout)) = note_parts.remove(part.name()) {
            let mut xml = String::new();
            part.read_to_string(&mut xml)?;
            let xml = notes.restore_anchors(&xml, layout)?;
            output.start_file(part.name(), options)?;
            output.write_all(xml.as_bytes())?;
        } else if let Some((sheet, notes)) = rich_note_parts.remove(part.name()) {
            let mut xml = String::new();
            part.read_to_string(&mut xml)?;
            let xml = notes.rich_text_or_original(xml, |error| {
                omitted.push(format!(
                    "工作表「{sheet}」的批注字符格式未迁移，已保留写入器生成的批注部件：{error:#}"
                ));
            });
            output.start_file(part.name(), options)?;
            output.write_all(xml.as_bytes())?;
        } else if let Some(relationships) = sheet_relationships.remove(part.name()) {
            let mut xml = String::new();
            part.read_to_string(&mut xml)?;
            let xml = hyperlinks::insert_relationships(xml, &relationships)?;
            output.start_file(part.name(), options)?;
            output.write_all(xml.as_bytes())?;
        } else if part.name() == "xl/workbook.xml"
            && (!names.is_empty()
                || !function_groups.is_empty()
                || external
                || workbook_protection.is_some()
                || file_sharing.is_some()
                || first_tab.is_some()
                || date_1904
                || style_xml.has_theme()
                || calculation_pending
                || has_pivots)
        {
            let mut xml = String::new();
            part.read_to_string(&mut xml)?;
            if !names.is_empty() {
                xml = check_defined_names(&xml, names)?;
            }
            if external {
                xml = links.workbook_xml(&xml)?;
                link_parts_seen += 1;
            }
            if date_1904 {
                set_1904_date_system(&mut xml)?;
            }
            if style_xml.has_theme() {
                style_xml.workbook_xml(&mut xml)?;
            }
            if calculation_pending {
                mark_calculation_pending(&mut xml)?;
            }
            if !function_groups.is_empty() {
                insert_function_groups(&mut xml, function_groups)?;
            }
            if let Some(markup) = &workbook_protection {
                protection::insert_before(&mut xml, &["bookViews", "sheets"], markup)?;
            }
            if let Some(markup) = &file_sharing {
                protection::insert_before(
                    &mut xml,
                    &["workbookPr", "workbookProtection", "bookViews", "sheets"],
                    markup,
                )?;
            }
            if let Some(index) = first_tab {
                // rust_xlsxwriter 0.101 writes index + 1 with set_first_tab.
                // BIFF and the Excel workbook view both use a zero-based index.
                let document = Document::parse(&xml)?;
                let view = document
                    .root_element()
                    .children()
                    .find(|node| node.has_tag_name((SHEET_NS, "bookViews")))
                    .and_then(|node| {
                        node.children()
                            .find(|view| view.has_tag_name((SHEET_NS, "workbookView")))
                    })
                    .context("missing workbook view in generated workbook")?;
                ensure!(
                    view.attribute("firstSheet").is_none(),
                    "unexpected firstSheet in generated workbook view"
                );
                let position = view.range().start + "<workbookView".len();
                xml.insert_str(position, &format!(" firstSheet=\"{index}\""));
            }
            if has_pivots {
                pivots.insert_workbook(&mut xml)?;
            }
            output.start_file(part.name(), options)?;
            output.write_all(xml.as_bytes())?;
            workbook_seen = true;
        } else if ((external || vba_project.is_some() || has_pivots)
            && matches!(
                part.name(),
                "xl/_rels/workbook.xml.rels" | "[Content_Types].xml"
            ))
            || (part.name() == "[Content_Types].xml"
                && (macro_enabled || !pictures.content_types.is_empty()))
        {
            let is_types = part.name() == "[Content_Types].xml";
            let (element, insertion) = if is_types {
                ("</Types>", &links.content_types)
            } else {
                ("</Relationships>", &links.relationships)
            };
            let mut xml = String::new();
            part.read_to_string(&mut xml)?;
            let end = xml
                .trim_end()
                .strip_suffix(element)
                .context("missing end of package metadata")?
                .len();
            xml.insert_str(end, insertion);
            if has_pivots {
                let pivot_markup = if is_types {
                    &pivots.content_types
                } else {
                    &pivots.workbook_relationships
                };
                xml.insert_str(end, pivot_markup);
                pivot_metadata_seen += 1;
            }
            if is_types && !pictures.content_types.is_empty() {
                xml.insert_str(end, &pictures.content_types);
                picture_content_types_seen = true;
            }
            if (macro_enabled && is_types) || (vba_project.is_some() && !is_types) {
                add_vba_metadata(&mut xml, is_types, vba_project.is_some())?;
                vba_metadata_seen += 1;
            }
            Document::parse(&xml).context("validate relationship and content type XML")?;
            output.start_file(part.name(), options)?;
            output.write_all(xml.as_bytes())?;
            if external {
                link_parts_seen += 1;
            }
        } else {
            output.raw_copy_file(part)?;
        }
    }
    ensure!(
        patches.is_empty(),
        "worksheet package parts missing: {:?}",
        patches.keys()
    );
    ensure!(
        chart_string_inputs == 0,
        "missing shared strings for chart cache inputs"
    );
    ensure!(
        workbook_seen
            || (names.is_empty()
                && function_groups.is_empty()
                && workbook_protection.is_none()
                && file_sharing.is_none()
                && first_tab.is_none()
                && !date_1904
                && !style_xml.has_theme()
                && !calculation_pending
                && !has_pivots),
        "missing workbook part for defined names, function groups, protection or view"
    );
    ensure!(
        geometry.is_empty(),
        "missing worksheet part for sheet layout"
    );
    ensure!(note_parts.is_empty(), "missing workbook note drawing part");
    for (part, (sheet, _)) in rich_note_parts {
        omitted.push(format!(
            "工作表「{sheet}」的批注字符格式未迁移：缺少目标批注部件 {part}"
        ));
    }
    ensure!(
        (dxfs.is_empty() && !has_pivot_formats && !style_xml.needs_style_patch()) || styles_seen,
        "missing styles part for imported formats"
    );
    ensure!(
        chart_date_bases.is_empty(),
        "missing chart part for fixed date base"
    );
    ensure!(
        pictures.replaced_parts.is_empty(),
        "missing chart drawing parts"
    );
    ensure!(
        pictures.content_types.is_empty() || picture_content_types_seen,
        "missing picture content type part"
    );
    ensure!(
        !external || link_parts_seen == 3,
        "incomplete external workbook package metadata"
    );
    ensure!(
        table_metadata.is_empty(),
        "missing generated table for source metadata"
    );
    for (name, xml) in &links.parts {
        output.start_file(name, options)?;
        output.write_all(xml.as_bytes())?;
    }
    if has_pivots {
        ensure!(
            pivot_metadata_seen == 2,
            "missing PivotTable package metadata"
        );
        for (name, xml) in pivots.parts {
            output.start_file(name, options)?;
            output.write_all(xml.as_bytes())?;
        }
    }
    for (name, relationships) in sheet_relationships {
        let xml = hyperlinks::insert_relationships(String::new(), &relationships)?;
        output.start_file(name, options)?;
        output.write_all(xml.as_bytes())?;
    }
    for (name, xml) in pictures.xml_parts {
        output.start_file(name, options)?;
        output.write_all(xml.as_bytes())?;
    }
    for (name, media) in pictures.media_parts {
        output.start_file(name, options)?;
        output.write_all(media)?;
    }
    let expected_vba_metadata = if vba_project.is_some() {
        2
    } else if macro_enabled {
        1
    } else {
        0
    };
    ensure!(
        vba_metadata_seen == expected_vba_metadata,
        "incomplete VBA package metadata"
    );
    if let Some(project) = vba_project {
        output.start_file("xl/vbaProject.bin", options)?;
        output.write_all(project)?;
    }
    Ok(output.finish()?.into_inner())
}

fn note_vml_path(xml: &str) -> Result<String> {
    let parsed = Document::parse(xml)?;
    let mut targets = parsed.root_element().children().filter(|child| {
        child.attribute("Type")
            == Some(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing",
            )
    });
    let relation = targets
        .next()
        .context("no VML drawing relationship for imported notes")?;
    ensure!(
        targets.next().is_none() && relation.attribute("TargetMode").is_none(),
        "ambiguous VML relationship for imported notes"
    );
    let target = relation
        .attribute("Target")
        .and_then(|target| target.strip_prefix("../drawings/vmlDrawing"))
        .and_then(|target| target.strip_suffix(".vml"))
        .filter(|id| !id.is_empty() && id.bytes().all(|byte| byte.is_ascii_digit()))
        .context("unexpected VML note drawing target")?;
    Ok(format!("xl/drawings/vmlDrawing{target}.vml"))
}

fn note_comments_path(xml: &str) -> Result<String> {
    let doc = Document::parse(xml)?;
    let mut matches = doc.root_element().children().filter(|child| {
        child.attribute("Type")
            == Some("http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments")
    });
    let relationship = matches
        .next()
        .context("missing legacy comments relationship")?;
    ensure!(
        matches.next().is_none() && relationship.attribute("TargetMode").is_none(),
        "ambiguous legacy comments relationship"
    );
    let target = relationship
        .attribute("Target")
        .and_then(|target| {
            target
                .strip_prefix("../")
                .or_else(|| target.strip_prefix("/xl/"))
        })
        .filter(|target| {
            target.ends_with(".xml")
                && target.split('/').all(|part| {
                    !part.is_empty() && part != "." && part != ".." && !part.contains(['\\', ':'])
                })
        })
        .context("unexpected legacy comments relationship target")?;
    Ok(format!("xl/{target}"))
}

/// Keep worksheet/formula parts byte-for-byte and change only the VBA
/// package declarations after checking the original document module hosts.
pub(super) fn attach_vba_project(
    workbook: &[u8],
    workbook_code_name: &str,
    source_sheets: &[super::biff::Sheet],
    project: &[u8],
) -> Result<Vec<u8>> {
    const RELS_PART: &str = "xl/_rels/workbook.xml.rels";
    const TYPES_PART: &str = "[Content_Types].xml";
    const VBA_PART: &str = "xl/vbaProject.bin";

    let mut archive = ZipArchive::new(Cursor::new(workbook))?;
    ensure!(!archive.file_names().any(|name| name.eq_ignore_ascii_case(VBA_PART)),
        "VBA 项目已存在");
    validate_vba_document_hosts(&mut archive, workbook_code_name, source_sheets)?;

    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    let mut output = ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let mut part = archive.by_index(index)?;
        if matches!(part.name(), TYPES_PART | RELS_PART) {
            let mut xml = String::new();
            part.read_to_string(&mut xml)?;
            add_vba_metadata(&mut xml, part.name() == TYPES_PART, true)?;
            output.start_file(part.name(), options)?;
            output.write_all(xml.as_bytes())?;
        } else {
            output.raw_copy_file(part)?;
        }
    }
    output.start_file(VBA_PART, options)?;
    output.write_all(project)?;
    Ok(output.finish()?.into_inner())
}

/// Validate an SDK-saved XLSM and keep its workbook parts while restoring the
/// original BIFF8 project streams. The SDK can reserialize the VBA container.
pub(super) fn restore_saved_vba_project(
    workbook: &[u8],
    workbook_code_name: &str,
    source_sheets: &[super::biff::Sheet],
    project: &[u8],
) -> Result<Vec<u8>> {
    const VBA_PART: &str = "xl/vbaProject.bin";
    let mut archive = ZipArchive::new(Cursor::new(workbook))?;
    ensure!(
        archive.file_names().filter(|name| name.eq_ignore_ascii_case(VBA_PART)).count() == 1,
        "XLSM 缺少唯一的 VBA 项目"
    );
    ensure!(!archive.by_name(VBA_PART)?.is_dir(), "XLSM 的 VBA 项目无效");
    ensure!(
        !archive.file_names().any(|name| {
            let lower = name.to_ascii_lowercase();
            lower.starts_with("xl/vbaprojectsignature")
                || lower == "xl/_rels/vbaproject.bin.rels"
                || lower.starts_with("_xmlsignatures/")
        }),
        "XLSM 含 VBA 或工作簿签名，无法安全替换 VBA 项目"
    );
    validate_vba_document_hosts(&mut archive, workbook_code_name, source_sheets)?;
    let mut types = String::new();
    archive.by_name("[Content_Types].xml")?.read_to_string(&mut types)?;
    let types = Document::parse(&types)?;
    let entries = types.root_element().children();
    ensure!(
        entries.clone().any(|node| {
            node.attribute("PartName") == Some("/xl/workbook.xml")
                && node.attribute("ContentType") == Some(crate::vba::WORKBOOK_TYPE)
        }) && entries.clone().any(|node| {
            (node.attribute("PartName") == Some("/xl/vbaProject.bin")
                || node.attribute("Extension") == Some("bin"))
                && node.attribute("ContentType") == Some(crate::vba::CONTENT_TYPE)
        }),
        "XLSM 的工作簿或 VBA 内容类型无效"
    );
    let mut rels = String::new();
    archive.by_name("xl/_rels/workbook.xml.rels")?.read_to_string(&mut rels)?;
    let rels = Document::parse(&rels)?;
    let mut vba_links = rels.root_element().children()
        .filter(|node| node.attribute("Type") == Some(crate::vba::REL_TYPE));
    ensure!(
        vba_links.next().is_some_and(|node| {
            matches!(node.attribute("Target"), Some("vbaProject.bin" | "/xl/vbaProject.bin"))
                && node.attribute("TargetMode").is_none()
        }) && vba_links.next().is_none(),
        "XLSM 的 VBA 项目关系无效"
    );

    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    let mut output = ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let part = archive.by_index(index)?;
        if part.name() == VBA_PART {
            output.start_file(VBA_PART, options)?;
            output.write_all(project)?;
        } else {
            output.raw_copy_file(part)?;
        }
    }
    Ok(output.finish()?.into_inner())
}

fn validate_vba_document_hosts<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    workbook_code_name: &str,
    source_sheets: &[super::biff::Sheet],
) -> Result<()> {
    const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const WORKSHEET_REL: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
    let mut workbook_xml = String::new();
    archive.by_name("xl/workbook.xml")?.read_to_string(&mut workbook_xml)?;
    let mut rels_xml = String::new();
    archive.by_name("xl/_rels/workbook.xml.rels")?.read_to_string(&mut rels_xml)?;
    let workbook = Document::parse(&workbook_xml)?;
    let root = workbook.root_element();
    let code_name = root.children()
        .find(|node| node.has_tag_name((SHEET_NS, "workbookPr")))
        .and_then(|node| node.attribute("codeName"));
    ensure!(code_name == Some(workbook_code_name), "VBA 工作簿代码名与源文件不一致");
    let sheets = root.children().find(|node| node.has_tag_name((SHEET_NS, "sheets")))
        .context("缺少工作表清单")?
        .children().filter(|node| node.has_tag_name((SHEET_NS, "sheet")));
    ensure!(sheets.clone().count() == source_sheets.len(), "VBA 工作表数量与源文件不一致");
    let rels = Document::parse(&rels_xml)?;
    for (sheet, source) in sheets.zip(source_sheets) {
        ensure!(sheet.attribute("name") == Some(source.name.as_str()),
            "VBA 工作表名称或顺序与源文件不一致");
        let id = sheet.attribute((REL_NS, "id")).context("缺少工作表关系 ID")?;
        let mut matches = rels.root_element().children()
            .filter(|rel| rel.attribute("Id") == Some(id));
        let rel = matches.next().context("找不到工作表关系")?;
        ensure!(matches.next().is_none() && rel.attribute("Type") == Some(WORKSHEET_REL)
            && rel.attribute("TargetMode").is_none(), "无法确认 VBA 工作表关系");
        let target = rel.attribute("Target").context("缺少工作表关系目标")?;
        let target = target.strip_prefix("/xl/").unwrap_or(target);
        ensure!(
            target.starts_with("worksheets/")
                && target.ends_with(".xml")
                && !target.contains(['\\', ':'])
                && target.split('/').all(|part| !matches!(part, "" | "." | "..")),
            "无效的 VBA 工作表路径"
        );
        let mut xml = String::new();
        archive.by_name(&format!("xl/{target}"))?.read_to_string(&mut xml)?;
        let sheet = Document::parse(&xml)?;
        let code_name = sheet.root_element().children()
            .find(|node| node.has_tag_name((SHEET_NS, "sheetPr")))
            .and_then(|node| node.attribute("codeName"));
        ensure!(code_name == source.layout.vba_name.as_deref(),
            "工作表「{}」的 VBA 代码名与源文件不一致", source.name);
    }

    Ok(())
}

fn add_vba_metadata(xml: &mut String, is_types: bool, has_project: bool) -> Result<()> {
    use crate::vba;
    let (element, markup) = if is_types {
        let document = Document::parse(xml)?;
        let workbook = document
            .root_element()
            .children()
            .find(|node| node.attribute("PartName") == Some("/xl/workbook.xml"))
            .context("missing workbook content type")?;
        let ty = workbook
            .attribute_node("ContentType")
            .context("missing workbook content type value")?;
        ensure!(
            ty.value()
                == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
            "unexpected workbook type before adding a VBA project"
        );
        let range = ty.range_value();
        xml.replace_range(range, vba::WORKBOOK_TYPE);
        if !has_project {
            return Ok(());
        }
        (
            "</Types>",
            format!(
                "<Override PartName=\"/xl/vbaProject.bin\" ContentType=\"{}\"/>",
                vba::CONTENT_TYPE
            ),
        )
    } else {
        let document = Document::parse(xml)?;
        ensure!(
            !document
                .root_element()
                .children()
                .any(
                    |node| node.attribute("Id") == Some("rIdRustToolsVbaProject")
                        || node.attribute("Type") == Some(vba::REL_TYPE)
                ),
            "duplicate VBA project relationship"
        );
        (
            "</Relationships>",
            format!(
                "<Relationship Id=\"rIdRustToolsVbaProject\" Type=\"{}\" Target=\"vbaProject.bin\"/>",
                vba::REL_TYPE
            ),
        )
    };
    let offset = xml
        .rfind(element)
        .context("missing end of VBA package metadata")?;
    xml.insert_str(offset, &markup);
    Ok(())
}

fn insert_tab_color(xml: &mut String, attributes: &str) -> Result<()> {
    let document = Document::parse(xml)?;
    let root = document.root_element();
    let tab_color = format!("<tabColor {attributes}/>");
    let Some(properties) = root
        .children()
        .find(|node| node.has_tag_name((SHEET_NS, "sheetPr")))
    else {
        let position = root
            .children()
            .find(|node| node.is_element())
            .context("missing worksheet elements")?
            .range()
            .start;
        xml.insert_str(position, &format!("<sheetPr>{tab_color}</sheetPr>"));
        return Ok(());
    };
    ensure!(
        !properties
            .children()
            .any(|node| node.has_tag_name((SHEET_NS, "tabColor"))),
        "unexpected generated tab color"
    );
    let range = properties.range();
    if xml[range.clone()].ends_with("/>") {
        xml.replace_range(range.end - 2..range.end, &format!(">{tab_color}</sheetPr>"));
    } else {
        let position = xml[range.clone()]
            .find('>')
            .context("invalid worksheet properties markup")?
            + range.start
            + 1;
        xml.insert_str(position, &tab_color);
    }
    Ok(())
}

fn set_1904_date_system(xml: &mut String) -> Result<()> {
    let document = Document::parse(xml)?;
    let properties = document
        .root_element()
        .children()
        .find(|node| node.has_tag_name((SHEET_NS, "workbookPr")));
    let Some(properties) = properties else {
        return protection::insert_before(
            xml,
            &["workbookProtection", "bookViews", "sheets"],
            r#"<workbookPr date1904="1"/>"#,
        );
    };
    if let Some(attribute) = properties.attribute_node("date1904") {
        let range = attribute.range_value();
        xml.replace_range(range, "1");
    } else {
        let position = properties.range().start + "<workbookPr".len();
        xml.insert_str(position, r#" date1904="1""#);
    }
    Ok(())
}

fn mark_calculation_pending(xml: &mut String) -> Result<()> {
    let document = Document::parse(xml)?;
    let properties = document
        .root_element()
        .children()
        .find(|node| node.has_tag_name((SHEET_NS, "calcPr")))
        .context("missing calculation properties in generated workbook")?;
    if let Some(flag) = properties.attribute_node("calcCompleted") {
        let range = flag.range_value();
        xml.replace_range(range, "0");
    } else {
        let position = properties.range().start + "<calcPr".len();
        xml.insert_str(position, r#" calcCompleted="0""#);
    }
    Ok(())
}

fn set_chart_1904_date_system(xml: &mut String) -> Result<()> {
    let document = Document::parse(xml)?;
    let root = document.root_element();
    ensure!(
        root.has_tag_name((CHART_NS, "chartSpace")),
        "invalid chart part"
    );
    if let Some(existing) = root
        .children()
        .find(|node| node.has_tag_name((CHART_NS, "date1904")))
    {
        if let Some(value) = existing.attribute_node("val") {
            let range = value.range_value();
            xml.replace_range(range, "1");
        }
    } else {
        let position = root
            .children()
            .find(|node| node.is_element())
            .context("missing chart contents")?
            .range()
            .start;
        xml.insert_str(position, r#"<c:date1904 val="1"/>"#);
    }
    Ok(())
}

fn insert_function_groups(xml: &mut String, groups: &[String]) -> Result<()> {
    ensure!(
        !Document::parse(xml)?
            .root_element()
            .children()
            .any(|node| node.has_tag_name((SHEET_NS, "functionGroups"))),
        "duplicate workbook function groups"
    );
    let mut markup = String::from(r#"<functionGroups builtInGroupCount="16">"#);
    for name in groups {
        let escaped = escape_text(name)?
            .replace('"', "&quot;")
            .replace('\n', "&#10;")
            .replace('\t', "&#9;");
        markup.push_str(&format!(r#"<functionGroup name="{escaped}"/>"#));
    }
    markup.push_str("</functionGroups>");
    protection::insert_before(
        xml,
        &["externalReferences", "definedNames", "calcPr"],
        &markup,
    )?;
    Ok(())
}

fn check_defined_names(xml: &str, names: &[DefinedName]) -> Result<String> {
    let document = Document::parse(xml)?;
    let expected: BTreeMap<_, _> = names
        .iter()
        .map(|name| ((name.scope, name.name.as_str()), name))
        .collect();
    let mut edits = Vec::new();
    for node in defined_name_nodes(&document) {
        let key = defined_name_key(node)?;
        let entry = expected
            .get(&key)
            .context("UNSUPPORTED: writer changed defined name or scope")?;
        let mut attributes = name_comment_attribute(entry)?;
        if entry.hidden {
            attributes.push_str(r#" hidden="1""#);
        }
        if !attributes.is_empty() {
            let name_attr = node
                .attribute_node("name")
                .context("missing defined name label")?;
            edits.push((name_attr.range().end, attributes));
        }
    }
    let mut manual_xml = String::new();
    for name in names.iter().filter(|name| name.is_builtin()) {
        // The public writer rejects Excel's reserved labels. Their label,
        // worksheet scope, and definition were checked against the BIFF input.
        let scope = name.scope.context("missing built-in name scope")?;
        let hidden = if name.hidden { " hidden=\"1\"" } else { "" };
        let comment = name_comment_attribute(name)?;
        manual_xml.push_str(&format!(
            "<definedName name=\"{}\" localSheetId=\"{scope}\"{hidden}{comment}>{}</definedName>",
            name.name,
            escape_text(&name.formula)?
        ));
    }
    for name in names.iter().filter(|name| name.vba.is_some()) {
        let vba = name.vba.as_ref().context("missing VBA name metadata")?;
        let label = escape_text(&name.name)?
            .replace('"', "&quot;")
            .replace('\n', "&#10;")
            .replace('\t', "&#9;");
        let scope = name
            .scope
            .map_or_else(String::new, |scope| format!(r#" localSheetId="{scope}""#));
        let hidden = if name.hidden { r#" hidden="1""# } else { "" };
        let comment = name_comment_attribute(name)?;
        let key = vba
            .shortcut
            .map_or_else(String::new, |key| format!(r#" shortcutKey="{key}""#));
        let category = vba
            .category
            .map_or_else(String::new, |id| format!(r#" functionGroupId="{id}""#));
        manual_xml.push_str(&format!(
            r#"<definedName name="{label}"{scope}{hidden}{comment} vbProcedure="1"{category}{key}>{}</definedName>"#,
            escape_text(&name.formula)?
        ));
    }
    if !manual_xml.is_empty() {
        let root = document.root_element();
        if let Some(node) = root
            .children()
            .find(|node| node.has_tag_name((SHEET_NS, "definedNames")))
        {
            let end = node.range().end;
            let closing = "</definedNames>";
            ensure!(xml[..end].ends_with(closing), "unexpected definedNames XML");
            edits.push((end - closing.len(), manual_xml));
        } else {
            let next = root
                .children()
                .find(|node| node.has_tag_name((SHEET_NS, "calcPr")))
                .context("missing calculation properties in generated workbook")?;
            edits.push((
                next.range().start,
                format!("<definedNames>{manual_xml}</definedNames>"),
            ));
        }
    }
    edits.sort_unstable_by_key(|(offset, _)| *offset);
    let mut result = xml.to_owned();
    for (offset, text) in edits.into_iter().rev() {
        result.insert_str(offset, &text);
    }
    let saved = Document::parse(&result).context("validate defined-name workbook XML")?;
    let mut expected = expected;
    for node in defined_name_nodes(&saved) {
        let key = defined_name_key(node)?;
        let entry = expected
            .remove(&key)
            .context("UNSUPPORTED: workbook output changed name or scope")?;
        ensure!(
            node.text().unwrap_or_default() == entry.formula
                && (node.attribute("hidden") == Some("1")) == entry.hidden
                && node.attribute("comment") == entry.comment.as_deref(),
            "UNSUPPORTED: workbook output changed definition, visibility or comment"
        );
        if let Some(vba) = &entry.vba {
            let category = node
                .attribute("functionGroupId")
                .map(str::parse::<u16>)
                .transpose()?;
            let shortcut = vba.shortcut.map(|key| key.to_string());
            ensure!(
                node.attribute("vbProcedure") == Some("1")
                    && category == vba.category
                    && node.attribute("shortcutKey") == shortcut.as_deref(),
                "UNSUPPORTED: workbook output changed VBA defined-name metadata"
            );
        }
    }
    ensure!(
        expected.is_empty(),
        "UNSUPPORTED: workbook output omitted defined names"
    );
    Ok(result)
}

fn name_comment_attribute(name: &DefinedName) -> Result<String> {
    let Some(comment) = &name.comment else {
        return Ok(String::new());
    };
    let escaped = escape_xml(comment, false)
        .context("write defined-name comment")?
        .replace('"', "&quot;")
        .replace('\n', "&#10;")
        .replace('\t', "&#9;");
    Ok(format!(r#" comment="{escaped}""#))
}

fn defined_name_nodes<'a, 'i>(document: &'a Document<'i>) -> impl Iterator<Item = Node<'a, 'i>> {
    document
        .descendants()
        .filter(|node| node.has_tag_name((SHEET_NS, "definedName")))
}

#[cfg(test)]
mod defined_name_tests {
    use super::*;

    #[test]
    fn defined_name_comments_follow_biff_name_scope_and_preserve_whitespace() -> Result<()> {
        use crate::biff_names::Names;

        let lbl = |scope: u16| {
            let mut raw = vec![0; 15];
            raw[3] = 3;
            raw[4] = 3;
            raw[8..10].copy_from_slice(&scope.to_le_bytes());
            raw.extend_from_slice(b"Key\x1e\x01\0");
            raw
        };
        let note = |label: &[u8], comment: &str| {
            let mut raw = vec![0x94, 8];
            raw.extend([0; 10]);
            raw.extend((label.len() as u16).to_le_bytes());
            raw.extend((comment.encode_utf16().count() as u16).to_le_bytes());
            raw.push(0);
            raw.extend_from_slice(label);
            raw.push(1);
            raw.extend(comment.encode_utf16().flat_map(u16::to_le_bytes));
            raw
        };
        let global = lbl(0);
        let local = lbl(1);
        let global_comment = "全局 & \"备注\"\n下一行";
        let local_comment = "工作表\t备注";
        let global_note = note(b"key", global_comment);
        let local_note = note(b"Key", local_comment);
        let mut names = Names::read(&[&global, &local], &["Data"], &[], &[], None)?;
        names.read_comments(&[
            (0x0018, &global),
            (0x0894, &global_note),
            (0x0018, &local),
            (0x0894, &local_note),
        ])?;
        let source = format!(
            r#"<workbook xmlns="{SHEET_NS}"><definedNames><definedName name="Key">1</definedName><definedName name="Key" localSheetId="0">1</definedName></definedNames><calcPr/></workbook>"#
        );
        let result = check_defined_names(&source, &names.into_definitions())?;
        let parsed = Document::parse(&result)?;
        let comments: Vec<_> = defined_name_nodes(&parsed)
            .map(|node| (node.attribute("localSheetId"), node.attribute("comment")))
            .collect();
        assert_eq!(
            comments,
            [
                (None, Some(global_comment)),
                (Some("0"), Some(local_comment))
            ]
        );

        let mut names = Names::read(&[&global], &["Data"], &[], &[], None)?;
        assert!(names.read_comments(&[(0x0894, &global_note)]).is_err());
        assert!(names
            .read_comments(&[(0x0018, &global), (0x0894, &note(b"Other", "text"))])
            .is_err());
        assert!(names
            .read_comments(&[(0x0018, &global), (0x0894, &global_note[..17])])
            .is_err());
        Ok(())
    }

    #[test]
    fn vba_defined_name_preserves_shortcut_scope_and_procedure() -> Result<()> {
        use crate::biff_names::Names;

        let record = |shortcut, group: u16, scope: u16, formula: &[u8]| {
            let mut raw = vec![0; 15];
            raw[..2].copy_from_slice(&(0x0d | group << 6).to_le_bytes());
            raw[2] = shortcut;
            raw[3] = 3;
            raw[4..6].copy_from_slice(&(formula.len() as u16).to_le_bytes());
            raw[8..10].copy_from_slice(&scope.to_le_bytes());
            raw.extend_from_slice(b"Run");
            raw.extend_from_slice(formula);
            raw
        };
        let global = record(b'G', 14, 0, &[]);
        let local = record(b'r', 0, 1, &[0x1c, 0x17]);
        let tabs = ["Data"];
        let groups = Default::default();
        let names =
            Names::read(&[&global, &local], &tabs, &[], &[], Some(&groups))?.into_definitions();
        let xml = format!(r#"<workbook xmlns="{SHEET_NS}"><calcPr/></workbook>"#);
        let actual = check_defined_names(&xml, &names)?;
        let doc = Document::parse(&actual)?;
        let rows: Vec<_> = defined_name_nodes(&doc).collect();
        assert_eq!(rows.len(), 2);
        assert_eq!(rows[0].attribute("shortcutKey"), Some("G"));
        assert_eq!(rows[0].attribute("functionGroupId"), Some("14"));
        assert_eq!(rows[0].attribute("hidden"), Some("1"));
        assert_eq!(rows[0].attribute("vbProcedure"), Some("1"));
        assert_eq!(rows[0].text().unwrap_or_default(), "");
        assert_eq!(rows[1].attribute("localSheetId"), Some("0"));
        assert_eq!(rows[1].attribute("shortcutKey"), Some("r"));
        assert_eq!(rows[1].text(), Some("#REF!"));
        assert!(Names::read(&[&global], &tabs, &[], &[], None).is_err());
        assert!(Names::read(&[&record(b'1', 14, 0, &[])], &tabs, &[], &[], Some(&groups)).is_err());
        assert!(Names::read(&[&record(0, 17, 0, &[])], &tabs, &[], &[], Some(&groups)).is_err());
        Ok(())
    }

    #[test]
    fn vba_custom_function_group_ids_have_workbook_definitions() -> Result<()> {
        use crate::biff_names::{read_function_groups, Names};

        let count = 16_u16.to_le_bytes();
        let label = "资金&报表";
        let mut encoded = vec![5, 0, 1];
        encoded.extend(label.encode_utf16().flat_map(u16::to_le_bytes));
        let groups = read_function_groups(&[(0x009c, &count), (0x009a, &encoded)])?;
        let mut name = vec![0; 15];
        name[..2].copy_from_slice(&(0x0c | 17_u16 << 6).to_le_bytes());
        name[3] = 3;
        name.extend_from_slice(b"Run");
        let names = Names::read(&[&name], &["Data"], &[], &[], Some(&groups))?.into_definitions();
        let mut xml = check_defined_names(
            &format!(
                r#"<workbook xmlns="{SHEET_NS}"><sheets/><externalReferences/><calcPr/></workbook>"#
            ),
            &names,
        )?;
        insert_function_groups(&mut xml, &groups.labels)?;
        let parsed = Document::parse(&xml)?;
        let children: Vec<_> = parsed
            .root_element()
            .children()
            .filter(|n| n.is_element())
            .collect();
        assert_eq!(
            children
                .iter()
                .map(|n| n.tag_name().name())
                .collect::<Vec<_>>(),
            [
                "sheets",
                "functionGroups",
                "externalReferences",
                "definedNames",
                "calcPr"
            ]
        );
        assert_eq!(children[1].attribute("builtInGroupCount"), Some("16"));
        assert_eq!(
            children[1]
                .first_element_child()
                .and_then(|node| node.attribute("name")),
            Some(label)
        );
        assert_eq!(
            defined_name_nodes(&parsed)
                .next()
                .and_then(|node| node.attribute("functionGroupId")),
            Some("17")
        );
        assert!(read_function_groups(&[(0x009a, &encoded)]).is_err());
        assert!(
            read_function_groups(&[(0x009c, &count), (0x009a, &encoded), (0x009a, &encoded)])
                .is_err()
        );
        Ok(())
    }

    #[test]
    fn vba_extended_function_group_binds_by_name_and_skips_legacy_id_gap() -> Result<()> {
        use crate::biff_names::{read_function_groups, Names};

        let count = 16_u16.to_le_bytes();
        let classic = b"\x03\0\0Old";
        let mut new = vec![0x98, 8];
        new.extend([0; 10]);
        new.extend_from_slice(b"\x03\0\0New");
        let mut name = vec![0; 15];
        name[0] = 0x0c;
        name[3] = 3;
        name.extend_from_slice(b"Run");
        let mut link = vec![0x99, 8];
        link.extend([0; 10]);
        link.extend_from_slice(b"\x03\0\x20\0\x03\0\0Run");
        let records = [
            (0x009c, count.as_slice()),
            (0x009a, classic.as_slice()),
            (0x0898, new.as_slice()),
            (0x0018, name.as_slice()),
            (0x0899, link.as_slice()),
        ];
        let groups = read_function_groups(&records)?;
        assert_eq!(groups.labels, ["Old", "New"]);
        let names = Names::read(&[&name], &["Data"], &[], &[], Some(&groups))?.into_definitions();
        let mut xml = check_defined_names(
            &format!(r#"<workbook xmlns="{SHEET_NS}"><sheets/><calcPr/></workbook>"#),
            &names,
        )?;
        insert_function_groups(&mut xml, &groups.labels)?;
        let parsed = Document::parse(&xml)?;
        assert_eq!(
            defined_name_nodes(&parsed)
                .next()
                .and_then(|node| node.attribute("functionGroupId")),
            Some("18")
        );

        let mut unassigned = records.to_vec();
        unassigned.remove(2);
        assert!(read_function_groups(&unassigned).is_err());
        let mut bad_link = link.clone();
        bad_link[19] = b'X';
        let mut foreign = records.to_vec();
        foreign[4] = (0x0899, &bad_link);
        assert!(read_function_groups(&foreign).is_err());
        Ok(())
    }
}

fn defined_name_key<'a>(node: Node<'a, '_>) -> Result<(Option<usize>, &'a str)> {
    let scope = node
        .attribute("localSheetId")
        .map(str::parse::<usize>)
        .transpose()?;
    let name = node
        .attribute("name")
        .context("missing defined name label")?;
    Ok((scope, name))
}

pub fn cell_nodes<'a, 'i>(document: &'a Document<'i>) -> impl Iterator<Item = Node<'a, 'i>> {
    document.descendants().filter(|node| {
        node.has_tag_name((SHEET_NS, "c"))
            && node
                .parent()
                .is_some_and(|parent| parent.has_tag_name((SHEET_NS, "row")))
    })
}

fn patch_sheet(xml: &str, mut patches: BTreeMap<String, CellPatch>) -> Result<String> {
    let document = Document::parse(xml)?;
    let mut output = String::with_capacity(xml.len());
    let mut last = 0;
    for cell in cell_nodes(&document) {
        let Some(address) = cell.attribute("r") else {
            continue;
        };
        let Some(patch) = patches.remove(address) else {
            continue;
        };
        let range = cell.range();
        output.push_str(&xml[last..range.start]);
        ensure!(
            cell.attributes()
                .all(|attr| attr.namespace().is_none() && matches!(attr.name(), "r" | "t" | "s")),
            "unsupported attributes at {address}"
        );
        let style = match cell.attribute_node("s") {
            Some(attr) => format!(" {}", &xml[attr.range()]),
            None => String::new(),
        };
        match patch {
            CellPatch::Formula { text, cache } => {
                let formula = cell
                    .children()
                    .find(|node| node.has_tag_name((SHEET_NS, "f")))
                    .with_context(|| format!("missing generated formula at {address}"))?;
                ensure!(
                    formula.attributes().len() == 0 && formula.text() == Some(text.as_str()),
                    "UNSUPPORTED: writer changed formula or formula kind at {address}"
                );
                let (kind, value) = match cache {
                    Some(cache) => {
                        let (kind, raw) = cache.render()?;
                        (kind, format!("<v>{raw}</v>"))
                    }
                    None => ("n", String::new()),
                };
                output.push_str(&format!(
                    "<c r=\"{address}\"{style} t=\"{kind}\">{}{value}</c>",
                    &xml[formula.range()]
                ));
            }
            CellPatch::ChartFormula { text, cache } => {
                let literal = cell
                    .children()
                    .find(|node| node.has_tag_name((SHEET_NS, "v")))
                    .and_then(|node| node.text())
                    .with_context(|| format!("missing chart cache input at {address}"))?;
                let matches = match &cache {
                    Cache::Number(value) => {
                        matches!(cell.attribute("t"), None | Some("n"))
                            && literal.parse::<f64>()? == value.parse::<f64>()?
                    }
                    Cache::Text(_) => {
                        cell.attribute("t") == Some("s") && literal.parse::<u32>().is_ok()
                    }
                    _ => false,
                };
                ensure!(
                    matches && cell.children().filter(|child| child.is_element()).count() == 1,
                    "unexpected chart cache input type at {address}"
                );
                let (kind, value) = cache.render()?;
                output.push_str(&format!(
                    "<c r=\"{address}\"{style} t=\"{kind}\"><f>{}</f><v>{value}</v></c>",
                    escape_text(&text)?
                ));
            }
            CellPatch::GroupResult { definition, cache } => {
                let start = format!("<c r=\"{address}\"{style}");
                output.push_str(&start);
                if let Some(cache) = cache {
                    let (kind, value) = cache.render()?;
                    output.push_str(&format!(
                        " t=\"{kind}\">{}<v>{value}</v></c>",
                        definition.as_deref().unwrap_or_default()
                    ));
                } else {
                    let definition =
                        definition.context("group result patch without definition or cache")?;
                    output.push_str(&format!(">{definition}</c>"));
                }
            }
            CellPatch::Error(value) => output.push_str(&format!(
                "<c r=\"{address}\"{style} t=\"e\"><v>{}</v></c>",
                escape_text(&value)?
            )),
            CellPatch::EmptyString => output.push_str(&format!(
                "<c r=\"{address}\"{style} t=\"inlineStr\"><is><t></t></is></c>"
            )),
            CellPatch::Blank => output.push_str(&format!("<c r=\"{address}\"{style}/>")),
        }
        last = range.end;
    }
    output.push_str(&xml[last..]);
    if !patches.is_empty() {
        output = restore_omitted_blank_cells(&output, patches)?;
    }
    Ok(output)
}

// rust_xlsxwriter omits unformatted blank cells during XML serialization. They
// must nevertheless be represented in the output without using numeric chart
// cache placeholders, which would be interpreted as zero by Excel.
fn restore_omitted_blank_cells(xml: &str, patches: BTreeMap<String, CellPatch>) -> Result<String> {
    let mut by_row = BTreeMap::<u32, Vec<(u32, String)>>::new();
    for (address, patch) in patches {
        ensure!(
            matches!(patch, CellPatch::Blank),
            "cell missing from generated worksheet: {address}"
        );
        let (row, col) = blank_address(&address)?;
        by_row.entry(row).or_default().push((col, address));
    }
    let document = Document::parse(xml)?;
    let mut insertions = BTreeMap::<usize, String>::new();
    let mut replacements = Vec::new();
    for row in document
        .descendants()
        .filter(|node| node.has_tag_name((SHEET_NS, "row")))
    {
        let Some(number) = row
            .attribute("r")
            .and_then(|value| value.parse::<u32>().ok())
        else {
            continue;
        };
        let Some(mut blanks) = by_row.remove(&number) else {
            continue;
        };
        blanks.sort_unstable_by_key(|(col, _)| *col);
        let row_xml = &xml[row.range()];
        if row_xml.ends_with("/>") {
            let mut replacement = row_xml[..row_xml.len() - 2].to_owned();
            replacement.push('>');
            for (_, address) in blanks {
                replacement.push_str(&format!("<c r=\"{address}\"/>"));
            }
            replacement.push_str("</row>");
            replacements.push((row.range(), replacement));
            continue;
        }
        let end = row.range().start + row_xml.rfind("</row>").context("missing row closing tag")?;
        let cells = row
            .children()
            .filter(|node| node.has_tag_name((SHEET_NS, "c")))
            .map(|node| {
                Ok((
                    blank_address(node.attribute("r").context("missing cell address")?)?.1,
                    node.range().start,
                ))
            })
            .collect::<Result<Vec<_>>>()?;
        for (col, address) in blanks {
            let at = cells
                .iter()
                .find(|(existing, _)| *existing > col)
                .map_or(end, |(_, at)| *at);
            insertions
                .entry(at)
                .or_default()
                .push_str(&format!("<c r=\"{address}\"/>"));
        }
    }
    ensure!(
        by_row.is_empty(),
        "rows missing from generated worksheet for blank cells: {:?}",
        by_row.keys()
    );
    let mut edits: Vec<_> = insertions
        .into_iter()
        .map(|(at, text)| (at..at, text))
        .chain(replacements)
        .collect();
    edits.sort_unstable_by_key(|(range, _)| std::cmp::Reverse(range.start));
    let mut output = xml.to_owned();
    for (range, replacement) in edits {
        output.replace_range(range, &replacement);
    }
    Ok(output)
}

fn blank_address(address: &str) -> Result<(u32, u32)> {
    let split = address.bytes().take_while(u8::is_ascii_uppercase).count();
    ensure!(
        split > 0 && split < address.len(),
        "invalid cell address: {address}"
    );
    let col = address[..split]
        .bytes()
        .try_fold(0u32, |value, byte| {
            value
                .checked_mul(26)?
                .checked_add(u32::from(byte - b'A' + 1))
        })
        .context("invalid cell column")?;
    let row = address[split..]
        .parse::<u32>()
        .context("invalid cell row")?;
    ensure!(row > 0 && col > 0, "invalid cell address: {address}");
    Ok((row, col))
}

#[cfg(test)]
mod blank_cell_tests {
    use super::{patch_sheet, CellPatch, SHEET_NS};
    use anyhow::Result;
    use std::collections::BTreeMap;

    #[test]
    fn restores_missing_blank_cells_in_column_order_and_empty_rows() -> Result<()> {
        let xml = format!(
            "<worksheet xmlns=\"{SHEET_NS}\"><sheetData><row r=\"10\"><c r=\"B10\"><v>1</v></c><c r=\"AB10\"><v>2</v></c></row><row r=\"100\"/></sheetData></worksheet>"
        );
        let patches = ["A10", "Z10", "AA10", "B100"]
            .into_iter()
            .map(|address| (address.to_owned(), CellPatch::Blank))
            .collect::<BTreeMap<_, _>>();
        let output = patch_sheet(&xml, patches)?;
        assert!(output.contains("<row r=\"10\"><c r=\"A10\"/><c r=\"B10\"><v>1</v></c><c r=\"Z10\"/><c r=\"AA10\"/><c r=\"AB10\"><v>2</v></c></row>"));
        assert!(output.contains("<row r=\"100\"><c r=\"B100\"/></row>"));
        roxmltree::Document::parse(&output)?;
        Ok(())
    }

    #[test]
    fn missing_nonblank_or_missing_row_is_an_error() {
        let xml = format!(
            "<worksheet xmlns=\"{SHEET_NS}\"><sheetData><row r=\"1\"/></sheetData></worksheet>"
        );
        assert!(patch_sheet(
            &xml,
            BTreeMap::from([("A1".into(), CellPatch::EmptyString)])
        )
        .is_err());
        assert!(patch_sheet(&xml, BTreeMap::from([("A2".into(), CellPatch::Blank)])).is_err());
    }
}

fn patch_geometry(xml: &str, layout: &Layout) -> Result<String> {
    let parsed = Document::parse(xml)?;
    let root = parsed.root_element();
    let mut edits = Vec::new();
    if layout.omit_default_page_setup {
        if let Some(page_setup) = root
            .children()
            .find(|node| node.has_tag_name((SHEET_NS, "pageSetup")))
        {
            edits.push((page_setup.range(), String::new()));
        }
    }
    if layout.exact_row_heights {
        for row in root
            .children()
            .find(|node| node.has_tag_name((SHEET_NS, "sheetData")))
            .into_iter()
            .flat_map(|node| {
                node.children()
                    .filter(|row| row.has_tag_name((SHEET_NS, "row")))
            })
        {
            let Some(index) = row
                .attribute("r")
                .and_then(|value| value.parse::<u32>().ok())
            else {
                continue;
            };
            let Some((height, _, _)) = index
                .checked_sub(1)
                .and_then(|index| u16::try_from(index).ok())
                .and_then(|index| layout.rows.get(&index))
            else {
                continue;
            };
            if *height == 0 {
                continue;
            }
            if let Some(attribute) = row.attribute_node("ht") {
                edits.push((
                    attribute.range_value(),
                    (f64::from(*height) / 20.0).to_string(),
                ));
            }
        }
    }
    if layout.hide_zero_values {
        let view = root
            .children()
            .find(|n| n.has_tag_name((SHEET_NS, "sheetViews")))
            .and_then(|n| {
                n.children()
                    .find(|v| v.has_tag_name((SHEET_NS, "sheetView")))
            })
            .context("missing worksheet view")?;
        let index = view.range().start + "<sheetView".len();
        edits.push((index..index, " showZeros=\"0\"".to_owned()));
    }
    let mut seen = 0;
    for column in root
        .children()
        .find(|n| n.has_tag_name((SHEET_NS, "cols")))
        .into_iter()
        .flat_map(|n| n.children().filter(|c| c.has_tag_name((SHEET_NS, "col"))))
    {
        let coord = |key| -> Result<u16> {
            Ok(column
                .attribute(key)
                .context("missing column index")?
                .parse()?)
        };
        let (mut first, end) = (coord("min")?, coord("max")?);
        let attributes: String = column
            .attributes()
            .filter(|a| !matches!(a.name(), "min" | "max" | "width" | "customWidth"))
            .map(|a| format!(" {}", &xml[a.range()]))
            .collect();
        let mut replacement = String::new();
        while first <= end {
            let width = *layout
                .widths
                .get(&(first - 1))
                .context("no source column width")?;
            let mut limit = first;
            while limit < end && layout.widths.get(&limit) == Some(&width) {
                limit += 1;
            }
            replacement.push_str(&format!(
                "<col min=\"{first}\" max=\"{limit}\" width=\"{}\" customWidth=\"1\"{attributes}/>",
                f64::from(width) / 256.0
            ));
            seen += usize::from(limit - first + 1);
            first = limit + 1;
        }
        edits.push((column.range(), replacement));
    }
    ensure!(
        seen == layout.widths.len(),
        "writer omitted source column widths"
    );
    if let Some(width) = layout.default_width {
        let node = root
            .children()
            .find(|n| n.has_tag_name((SHEET_NS, "sheetFormatPr")))
            .context("missing default worksheet dimensions")?;
        if let Some(attr) = node.attribute_node("defaultColWidth") {
            edits.push((attr.range_value(), width.to_string()));
        } else {
            let start = node.range().start + "<sheetFormatPr".len();
            edits.push((start..start, format!(" defaultColWidth=\"{width}\"")));
        }
    }
    edits.sort_unstable_by_key(|(range, _)| range.start);
    let mut output = xml.to_owned();
    for (range, replacement) in edits.into_iter().rev() {
        output.replace_range(range, &replacement);
    }
    Document::parse(&output).context("validate output worksheet layout")?;
    Ok(output)
}

pub(super) fn escape_text(value: &str) -> Result<String> {
    escape_xml(value, true)
}

fn escape_xml(value: &str, protect_excel_escapes: bool) -> Result<String> {
    let mut escaped = String::with_capacity(value.len());
    for (index, ch) in value.char_indices() {
        match ch {
            '&' => escaped.push_str("&amp;"),
            '<' => escaped.push_str("&lt;"),
            '>' => escaped.push_str("&gt;"),
            '\r' => escaped.push_str("&#13;"),
            '\t' | '\n' => escaped.push(ch),
            '_' if protect_excel_escapes
                && value
                    .as_bytes()
                    .get(index + 1..index + 7)
                    .is_some_and(|suffix| {
                        matches!(suffix[0], b'x' | b'X')
                            && suffix[1..5].iter().all(u8::is_ascii_hexdigit)
                            && suffix[5] == b'_'
                    }) =>
            {
                escaped.push_str("_x005F_")
            }
            c if c >= '\u{20}' && !matches!(c, '\u{fffe}' | '\u{ffff}') => escaped.push(c),
            _ => bail!("UNSUPPORTED: formula cache contains a non-XML character"),
        }
    }
    Ok(escaped)
}
