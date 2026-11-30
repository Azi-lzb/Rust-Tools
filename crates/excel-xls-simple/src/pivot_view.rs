use crate::biff::{unicode, word};
use crate::package::{escape_text, SHEET_NS};
use crate::style::StyleRecords;
use anyhow::{bail, ensure, Context, Result};
use rust_xlsxwriter::utility::row_col_to_cell;
use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write;

const VIEW: u16 = 0x00b0;

struct PageItems {
    indexes: Vec<Option<u16>>,
    hidden_count: usize,
}

pub(super) struct PivotView {
    pub cache_index: usize,
    pub name: String,
    pub field_count: usize,
    pub field_captions: Vec<Option<String>>,
    pub shared_indexes: Vec<(usize, u16)>,
    pub xml: String,
    pub custom_data_format: Option<String>,
}

pub(super) fn read_views(
    records: &[(u16, &[u8])],
    styles: &StyleRecords<'_>,
    mut report: impl FnMut(usize, anyhow::Error),
) -> Result<Vec<PivotView>> {
    let mut views = Vec::new();
    let mut dropdowns = BTreeSet::new();
    for &(kind, body) in records {
        if kind == 0x005d && is_page_dropdown(body) {
            ensure!(
                dropdowns.insert(word(&body[6..])),
                "duplicate BIFF dropdown object ID"
            );
        }
    }
    for (i, &(kind, header)) in records.iter().enumerate() {
        if kind == VIEW {
            let mut remaining = dropdowns.clone();
            match read_view(header, &records[i + 1..], styles, &mut remaining) {
                Ok(view) => {
                    dropdowns = remaining;
                    views.push(view);
                }
                Err(error) => report(i, error),
            }
        }
    }
    Ok(views)
}

fn is_page_dropdown(body: &[u8]) -> bool {
    if body.len() < 22 || body[..6] != [0x15, 0, 0x12, 0, 0x14, 0] || word(&body[8..]) & 0x0100 == 0
    {
        return false;
    }
    let mut tail = &body[22..];
    while let Some(head) = tail.get(..4) {
        let kind = word(head);
        let size = usize::from(word(&head[2..]));
        if kind == 0x0013 {
            // Worksheet UI dropdowns for other features share the same FtCmo
            // type. Require the pivot-page list class and no linked formula.
            return size >= tail.len() - 4
                && tail.get(4..6) == Some(&[0, 0])
                && tail
                    .get(10..12)
                    .is_some_and(|flags| flags[0] & 1 != 0 && flags[1] == 1);
        }
        let Some(next) = tail.get(4 + size..) else {
            break;
        };
        tail = next;
    }
    false
}

fn read_view(
    header: &[u8],
    mut records: &[(u16, &[u8])],
    styles: &StyleRecords<'_>,
    dropdowns: &mut BTreeSet<u16>,
) -> Result<PivotView> {
    ensure!(header.len() >= 46, "short BIFF PivotTable view");
    let get = |offset| word(&header[offset..]);
    let [row, end_row, col, end_col, header_row, data_row, data_col] =
        [0, 2, 4, 6, 8, 10, 12].map(get);
    let [row_fields, col_fields, page_fields, data_fields] = [24, 26, 28, 30].map(get);
    ensure!(
        row_fields == 1 && col_fields <= 1 && data_fields == 1
            && get(16) == 0
            && matches!(get(18), 1 | 2)
            && get(20) == u16::MAX,
        "UNSUPPORTED: PivotTable requires one row field, at most one column field and one value field"
    );
    ensure!(
        row <= header_row
            && header_row.checked_add(col_fields) == Some(data_row)
            && data_row <= end_row
            && col < data_col
            && data_col <= end_col
            && end_col < 256,
        "invalid PivotTable location"
    );
    let field_count = usize::from(get(22));
    let row_count = usize::from(get(32));
    let col_count = usize::from(get(34));
    ensure!(
        (2..=256).contains(&field_count)
            && usize::from(row_fields + col_fields) + usize::from(page_fields) + 1 <= field_count
            && row_count == usize::from(end_row - data_row) + 1
            && col_count == usize::from(end_col - data_col) + 1
            && (col_fields != 0 || col_count == 1),
        "invalid PivotTable field or line count"
    );
    let flags = get(36);
    let mut format_id = get(38);
    ensure!(
        format_id <= 20 || (4097..=4117).contains(&format_id),
        "UNSUPPORTED: BIFF PivotTable autoformat ID"
    );
    let mut names = &header[44..];
    let name = take_string(&mut names, usize::from(get(40)))?;
    let caption = take_string(&mut names, usize::from(get(42)))?;
    ensure!(
        names.is_empty() && !name.is_empty() && !caption.is_empty(),
        "invalid PivotTable name or caption"
    );

    let mut fields = String::new();
    let mut field_captions = Vec::with_capacity(field_count);
    let mut active_row_field = None;
    let mut active_col_field = None;
    let mut active_data_field = None;
    let mut active_page_fields = BTreeMap::new();
    for field in 0..field_count {
        let data = take(&mut records, 0x00b1)?;
        ensure!(data.len() >= 10, "truncated BIFF PivotTable field");
        let field_caption = optional_caption(&data[10..], word(&data[8..]), 255, false)
            .context("invalid BIFF PivotTable field caption")?;
        let axis = word(data);
        ensure!(
            matches!(axis, 0 | 1 | 2 | 4 | 8),
            "UNSUPPORTED: PivotTable field axis"
        );
        let subtotal_count = word(&data[2..]);
        let subtotal = word(&data[4..]);
        ensure!(
            (subtotal_count, subtotal) == (0, 0) || (subtotal_count, subtotal) == (1, 1),
            "UNSUPPORTED: custom PivotTable subtotal"
        );
        let item_count = usize::from(word(&data[6..]));
        ensure!(
            matches!(axis, 1 | 2 | 4) || item_count == 0,
            "UNSUPPORTED: PivotTable items on a value or unused field"
        );
        let mut items = String::new();
        let mut item_indexes = Vec::with_capacity(item_count);
        let mut used_indexes = BTreeSet::new();
        let mut item_captions = BTreeSet::new();
        let mut hidden_count = 0;
        for _ in 0..item_count {
            let item = take(&mut records, 0x00b2)?;
            ensure!(item.len() >= 8, "truncated BIFF PivotTable item");
            let item_caption = optional_caption(&item[8..], word(&item[6..]), 254, true)
                .context("invalid BIFF PivotTable item caption")?;
            let mut item_name = String::new();
            if let Some(caption) = item_caption {
                ensure!(
                    item_captions.insert(caption.to_uppercase()),
                    "duplicate PivotTable item caption"
                );
                write!(item_name, " n=\"{}\"", attribute(&caption)?)?;
            }
            let kind = word(item);
            let flags = word(&item[2..]);
            let index = word(&item[4..]);
            match (kind, flags) {
                (0, _) if index < 0x7fff && flags & !0x0013 == 0 => {
                    ensure!(
                        used_indexes.insert(index),
                        "duplicate cache index in PivotTable field"
                    );
                    let hidden = flags & 1;
                    hidden_count += usize::from(hidden);
                    write!(items, "<item x=\"{index}\" h=\"{hidden}\"")?;
                    if flags & 0x0002 != 0 {
                        // Excel writes false for an item whose details are collapsed.
                        items.push_str(" sd=\"0\"");
                    }
                    if flags & 0x0010 != 0 {
                        items.push_str(" m=\"1\"");
                    }
                    write!(items, "{item_name}/>")?;
                    item_indexes.push(Some(index));
                }
                (1, 0) if subtotal == 1 => {
                    write!(items, "<item t=\"default\"{item_name}/>")?;
                    item_indexes.push(None);
                }
                _ => bail!("UNSUPPORTED: PivotTable item type or flags"),
            }
        }
        let ext = take(&mut records, 0x0100)?;
        ensure!(
            (ext.len() == 10 || (ext.len() >= 20 && ext[12..20] == [0; 8]))
                && ext[8..10] == [0, 0]
                && word(ext) & !0x543f == 0,
            "UNSUPPORTED: extended PivotTable field settings"
        );
        let ext_flags = word(ext);
        write!(
            fields,
            "<pivotField showAll=\"{}\" defaultSubtotal=\"{}\"",
            ext_flags & 1,
            subtotal
        )?;
        if ext_flags & 0x4000 != 0 {
            write!(fields, " insertPageBreak=\"1\"")?;
        }
        if let Some(caption) = &field_caption {
            write!(fields, " name=\"{}\"", attribute(caption)?)?;
        }
        field_captions.push(field_caption);
        if ext.len() >= 20 {
            if let Some(subtotal_caption) =
                optional_caption(&ext[20..], word(&ext[10..]), 255, false)
                    .context("invalid BIFF PivotTable subtotal caption")?
            {
                ensure!(
                    matches!(axis, 1 | 2) && subtotal == 1,
                    "UNSUPPORTED: PivotTable subtotal caption without a row or column subtotal"
                );
                write!(
                    fields,
                    " subtotalCaption=\"{}\"",
                    attribute(&subtotal_caption)?
                )?;
            }
        }
        for (n, key) in [
            "dragToRow",
            "dragToCol",
            "dragToPage",
            "dragOff",
            "dragToData",
        ]
        .into_iter()
        .enumerate()
        {
            let enabled = (ext_flags >> (n + 1)) & 1;
            write!(
                fields,
                " {key}=\"{}\"",
                if n == 4 { 1 - enabled } else { enabled }
            )?;
        }
        if matches!(axis, 1 | 2) {
            let (slot, label) = if axis == 1 {
                (&mut active_row_field, "axisRow")
            } else {
                (&mut active_col_field, "axisCol")
            };
            ensure!(
                slot.replace((field, item_indexes)).is_none(),
                "multiple PivotTable fields on one axis"
            );
            write!(
                fields,
                " axis=\"{label}\"><items count=\"{item_count}\">{items}</items></pivotField>"
            )?;
        } else if axis == 4 {
            ensure!(
                item_indexes.iter().flatten().count() > hidden_count,
                "invalid PivotTable page field has no visible item"
            );
            active_page_fields.insert(
                field,
                PageItems {
                    indexes: item_indexes,
                    hidden_count,
                },
            );
            write!(
                fields,
                " axis=\"axisPage\" multipleItemSelectionAllowed=\"{}\"><items count=\"{item_count}\">{items}</items></pivotField>",
                u8::from(hidden_count != 0)
            )?;
        } else {
            if axis == 8 {
                ensure!(
                    active_data_field.replace(field).is_none(),
                    "multiple PivotTable data fields"
                );
                fields.push_str(" dataField=\"1\"");
            }
            fields.push_str("/>");
        }
    }
    let (row_field, items) = active_row_field.context("missing PivotTable row field")?;
    let data_field = active_data_field.context("missing PivotTable data field")?;
    check_axis_binding(&mut records, row_field)?;
    ensure!(
        active_col_field.is_some() == (col_fields != 0),
        "PivotTable column field count mismatch"
    );
    if let Some((field, _)) = &active_col_field {
        check_axis_binding(&mut records, *field)?;
    }
    ensure!(
        active_page_fields.len() == usize::from(page_fields),
        "PivotTable page field count mismatch"
    );
    let mut shared_indexes = Vec::new();
    let (pages, uses_hidden_items) = read_page_fields(
        &mut records,
        active_page_fields,
        dropdowns,
        &mut shared_indexes,
    )?;
    let data = take(&mut records, 0x00c5)?;
    ensure!(
        data.len() >= 15 && usize::from(word(data)) == data_field,
        "invalid PivotTable data field"
    );
    let (data_options, custom_data_format) =
        data_field_options(data, (row_field, &items), active_col_field.as_ref(), styles)?;
    let aggregate = match word(&data[2..]) {
        0 => "sum",
        1 => "count",
        2 => "average",
        3 => "max",
        4 => "min",
        5 => "product",
        6 => "countNums",
        7 => "stdDev",
        8 => "stdDevp",
        9 => "var",
        10 => "varp",
        _ => bail!("UNSUPPORTED: PivotTable aggregation function"),
    };
    let mut caption_data = &data[14..];
    let data_name = take_string(&mut caption_data, usize::from(word(&data[12..])))?;
    ensure!(
        caption_data.is_empty() && !data_name.is_empty(),
        "invalid PivotTable data field name"
    );
    let row_lines = take(&mut records, 0x00b5)?;
    let col_lines = take(&mut records, 0x00b5)?;
    let rows = axis_items(row_lines, row_count, row_field, &items, &mut shared_indexes)?;
    let mut columns = String::new();
    if let Some((field, items)) = active_col_field {
        write!(columns, "<colFields count=\"1\"><field x=\"{field}\"/></colFields><colItems count=\"{col_count}\">{}</colItems>",
            axis_items(col_lines, col_count, field, &items, &mut shared_indexes)?)?;
    } else {
        ensure!(
            col_lines == [0; 8],
            "UNSUPPORTED: nontrivial PivotTable column line"
        );
        columns.push_str("<colItems count=\"1\"><i><x/></i></colItems>");
    }
    let extras = take(&mut records, 0x00f1)?;
    ensure!(
        extras.len() >= 24
            && extras[..2] == [0, 0]
            && extras[8..10] == [0; 2]
            && word(&extras[14..]) & !0x03ff == 0
            && extras[17] == 0
            && extras[18..24] == [255; 6],
        "UNSUPPORTED: PivotTable selections or custom formats"
    );
    let cache_index = usize::from(get(14));
    let first = row_col_to_cell(u32::from(row), col);
    let last = row_col_to_cell(u32::from(end_row), end_col);
    let mut view_options = String::new();
    let page_location = page_layout(extras, page_fields, row, col, &mut view_options)?;
    for (mask, key) in [
        (1, "enableWizard"),
        (2, "enableDrill"),
        (4, "enableFieldProperties"),
        (8, "preserveFormatting"),
        (16, "mergeItem"),
        (32, "showError"),
        (64, "showMissing"),
    ] {
        write!(
            view_options,
            " {key}=\"{}\"",
            u8::from(extras[16] & mask != 0)
        )?;
    }
    let mut captions = &extras[24..];
    for (offset, key) in [(2, "errorCaption"), (4, "missingCaption"), (6, "tag")] {
        let count = word(&extras[offset..]);
        if count != u16::MAX {
            let text = take_string(&mut captions, usize::from(count))
                .with_context(|| format!("invalid BIFF PivotTable {key}"))?;
            write!(view_options, " {key}=\"{}\"", attribute(&text)?)?;
        }
    }
    ensure!(
        captions.is_empty(),
        "extra bytes after PivotTable view captions"
    );
    let subtotal_hidden = extras[16] & 128 != 0;
    ensure!(
        !uses_hidden_items || !subtotal_hidden,
        "UNSUPPORTED: PivotTable multi-selection includes hidden items in totals"
    );
    write!(
        view_options,
        " subtotalHiddenItems=\"{}\"",
        u8::from(subtotal_hidden)
    )?;
    for (bit, key) in [
        "useAutoFormatting",
        "applyNumberFormats",
        "applyFontFormats",
        "applyAlignmentFormats",
        "applyBorderFormats",
        "applyPatternFormats",
        "applyWidthHeightFormats",
    ]
    .into_iter()
    .enumerate()
    {
        write!(view_options, " {key}=\"{}\"", (flags >> (bit + 3)) & 1)?;
    }
    let style = if records.first().is_some_and(|(kind, _)| *kind == 0x0802) {
        extended_view(
            &mut records,
            &name,
            &mut format_id,
            &mut view_options,
            styles,
        )?
    } else {
        String::new()
    };
    ensure!(
        !records.first().is_some_and(|(kind, _)| matches!(
            *kind,
            0x0802 | 0x080c | 0x0810 | 0x0864 | 0x00f7 | 0x00fb | 0x003c
        )),
        "UNSUPPORTED: extended PivotTable view metadata"
    );
    ensure!(
        format_id <= 20 || (4097..=4117).contains(&format_id),
        "UNSUPPORTED: extended PivotTable autoformat ID"
    );
    write!(view_options, " autoFormatId=\"{format_id}\"")?;
    let xml = format!(concat!(
        "<pivotTableDefinition xmlns=\"{}\" name=\"{}\" cacheId=\"{}\" dataCaption=\"{}\" rowGrandTotals=\"{}\" colGrandTotals=\"{}\" ",
        "compact=\"0\" compactData=\"0\" outline=\"0\"{}>",
        "<location ref=\"{}:{}\" firstHeaderRow=\"{}\" firstDataRow=\"{}\" firstDataCol=\"{}\"{}/>",
        "<pivotFields count=\"{}\">{}</pivotFields><rowFields count=\"1\"><field x=\"{}\"/></rowFields><rowItems count=\"{}\">{}</rowItems>",
        "{}{}<dataFields count=\"1\"><dataField name=\"{}\" fld=\"{}\" subtotal=\"{}\"{}/></dataFields>{}</pivotTableDefinition>"
        ), SHEET_NS, attribute(&name)?, cache_index, attribute(&caption)?, flags & 1, (flags >> 1) & 1,
        view_options, first, last, header_row-row, data_row-row, data_col-col, page_location, field_count, fields, row_field, row_count, rows, columns, pages, attribute(&data_name)?, data_field, aggregate, data_options, style);
    Ok(PivotView {
        cache_index,
        name,
        field_count,
        field_captions,
        shared_indexes,
        xml,
        custom_data_format,
    })
}

fn read_page_fields(
    records: &mut &[(u16, &[u8])],
    mut fields: BTreeMap<usize, PageItems>,
    dropdowns: &mut BTreeSet<u16>,
    shared_indexes: &mut Vec<(usize, u16)>,
) -> Result<(String, bool)> {
    if fields.is_empty() {
        return Ok((String::new(), false));
    }
    let definitions = take(records, 0x00b6)?;
    ensure!(
        definitions.len() == fields.len() * 6,
        "invalid PivotTable page field record length"
    );
    let mut output = format!("<pageFields count=\"{}\">", fields.len());
    let mut uses_hidden_items = false;
    for entry in definitions.chunks_exact(6) {
        let field = usize::from(word(entry));
        let items = fields
            .remove(&field)
            .context("invalid or repeated PivotTable page field")?;
        let object = word(&entry[4..]);
        ensure!(
            object != 0 && dropdowns.remove(&object),
            "missing or repeated PivotTable page dropdown object"
        );
        let filter = word(&entry[2..]);
        write!(output, "<pageField fld=\"{field}\"")?;
        if filter != 0x7ffd {
            ensure!(
                items.hidden_count == 0,
                "UNSUPPORTED: PivotTable page field has both a selected index and hidden items"
            );
            ensure!(
                filter < 0x7ffd
                    && items
                        .indexes
                        .get(usize::from(filter))
                        .is_some_and(Option::is_some),
                "invalid PivotTable page filter item"
            );
            write!(output, " item=\"{filter}\"")?;
        }
        uses_hidden_items |= items.hidden_count != 0;
        shared_indexes.extend(
            items
                .indexes
                .into_iter()
                .flatten()
                .map(|index| (field, index)),
        );
        output.push_str("/>");
    }
    output.push_str("</pageFields>");
    Ok((output, uses_hidden_items))
}

fn page_layout(
    extras: &[u8],
    count: u16,
    body_row: u16,
    body_col: u16,
    options: &mut String,
) -> Result<String> {
    let rows = word(&extras[10..]);
    let cols = word(&extras[12..]);
    let layout = word(&extras[14..]) & 0x01ff;
    if count == 0 {
        ensure!(
            (rows, cols, layout) == (0, 0, 0),
            "unexpected PivotTable page layout without filters"
        );
        return Ok(String::new());
    }
    let across = layout & 1;
    let wrap = layout >> 1;
    let line = if wrap == 0 { count } else { wrap.min(count) };
    let lines = count.div_ceil(line);
    let expected = if across == 0 {
        (line, lines)
    } else {
        (lines, line)
    };
    ensure!(
        (rows, cols) == expected && body_row > rows && u32::from(body_col) + u32::from(cols) <= 256,
        "invalid or unsupported PivotTable page layout"
    );
    write!(
        options,
        " pageOverThenDown=\"{across}\" pageWrap=\"{wrap}\""
    )?;
    Ok(format!(" rowPageCount=\"{rows}\" colPageCount=\"{cols}\""))
}

fn data_field_options(
    data: &[u8],
    row: (usize, &[Option<u16>]),
    column: Option<&(usize, Vec<Option<u16>>)>,
    styles: &StyleRecords<'_>,
) -> Result<(String, Option<String>)> {
    let calculation = word(&data[4..]);
    let show_as = match calculation {
        0 => None,
        1 => Some("difference"),
        2 => Some("percent"),
        3 => Some("percentDiff"),
        4 => Some("runTotal"),
        5 => Some("percentOfRow"),
        6 => Some("percentOfCol"),
        7 => Some("percentOfTotal"),
        8 => Some("index"),
        _ => bail!("UNSUPPORTED: PivotTable data field display calculation {calculation}"),
    };
    let mut attributes = String::new();
    if let Some(show_as) = show_as {
        write!(attributes, " showDataAs=\"{show_as}\"")?;
    }
    if (1..=4).contains(&calculation) {
        let field = usize::from(word(&data[6..]));
        let items = if field == row.0 {
            row.1
        } else {
            column
                .filter(|(col, _)| *col == field)
                .map(|(_, items)| items.as_slice())
                .context("UNSUPPORTED: PivotTable calculation base is not on a supported axis")?
        };
        write!(attributes, " baseField=\"{field}\"")?;
        if calculation != 4 {
            let index = word(&data[8..]);
            let base = match index {
                0x7ffb => 1048828,
                0x7ffc => 1048829,
                index if items.get(usize::from(index)).is_some_and(Option::is_some) => {
                    u32::from(index)
                }
                _ => bail!("invalid PivotTable calculation base item"),
            };
            write!(attributes, " baseItem=\"{base}\"")?;
        }
    }
    let id = word(&data[10..]);
    if let Some(code) = styles.custom_number_format(id) {
        ensure!(
            !code.is_empty(),
            "empty BIFF PivotTable data field number format {id}"
        );
        return Ok((attributes, Some(code.to_owned())));
    }
    match id {
        0 => (),
        id @ (1..=4 | 9..=22 | 37..=40 | 45..=49) => {
            write!(attributes, " numFmtId=\"{id}\"")?;
        }
        id => bail!("UNSUPPORTED: PivotTable data field number format {id}"),
    }
    Ok((attributes, None))
}

fn extended_view(
    records: &mut &[(u16, &[u8])],
    name: &str,
    format_id: &mut u16,
    options: &mut String,
    styles: &StyleRecords<'_>,
) -> Result<String> {
    let tag = take(records, 0x0802)?;
    ensure!(
        tag.len() >= 21
            && tag[..6] == [2, 8, 0, 0, 1, 0]
            && word(&tag[6..]) <= 1
            && u32::from_le_bytes(tag[8..12].try_into()?) & !0x0003 == 0
            && tag[12] != u8::MAX
            && tag[13..16] == [0, 16, 0],
        "UNSUPPORTED: PivotTable cache validity, refresh or external metadata"
    );
    let mut name_raw = &tag[18..];
    ensure!(
        take_string(&mut name_raw, usize::from(word(&tag[16..])))? == name && name_raw.len() == 2,
        "PivotTable extension name differs from the view"
    );
    write!(
        options,
        " updatedVersion=\"{}\" minRefreshableVersion=\"0\"",
        tag[12]
    )?;

    let ex = take(records, 0x0810)?;
    ensure!(
        ex.len() >= 17
            && ex[..8] == [0x10, 8, 0, 0, 0, 0, 0, 0]
            && matches!(ex[8..12], [0, 0, 0, 0] | [0x20, 0, 0, 0]),
        "UNSUPPORTED: extended PivotTable print or outline settings"
    );
    write!(
        options,
        " itemPrintTitles=\"{}\"",
        u8::from(ex[8] & 0x20 != 0)
    )?;
    let value = word(&ex[12..]);
    if value != 1 {
        *format_id = value;
    }
    let caption_size = usize::from(word(&ex[14..]));
    if caption_size == 0 {
        ensure!(
            ex[16..] == [0],
            "invalid empty PivotTable grand total caption"
        );
    } else {
        let mut caption = &ex[16..];
        let display = take_string(&mut caption, caption_size)?;
        ensure!(
            caption.is_empty(),
            "extra bytes in PivotTable grand total caption"
        );
        write!(options, " grandTotalCaption=\"{}\"", attribute(&display)?)?;
    }

    if !records.first().is_some_and(|(kind, _)| *kind == 0x0864) {
        return Ok(String::new());
    }
    let identity = take(records, 0x0864)?;
    ensure!(
        identity.len() >= 15 && identity[..6] == [0x64, 8, 0, 0, 0, 0],
        "unsupported PivotTable extension identity"
    );
    let length = usize::from(word(&identity[12..]));
    let mut value = &identity[14..];
    ensure!(
        u32::from_le_bytes(identity[6..10].try_into()?) as usize == length
            && take_string(&mut value, length)? == name
            && value.is_empty(),
        "PivotTable extension identity mismatch"
    );
    let mut seen = [false; 2];
    let mut style = None;
    loop {
        let item = take(records, 0x0864)?;
        ensure!(
            item.len() >= 6 && item[..5] == [0x64, 8, 0, 0, 0],
            "UNSUPPORTED: nested PivotTable extension class"
        );
        match (item[5], &item[6..]) {
            (0x02, [version, flags, 0, 0, 0, 0])
                if *version <= 4 && flags & !0x47 == 0 && !seen[0] =>
            {
                seen[0] = true;
                write!(options, " createdVersion=\"{version}\" showItems=\"{}\" editData=\"{}\" disableFieldList=\"{}\" showMultipleLabel=\"{}\"", flags & 1, (flags >> 1) & 1, (flags >> 2) & 1, (flags >> 6) & 1)?;
            }
            (0x19, [0, 0, member_tips @ (0 | 0x40), 0, 0, 0]) if !seen[1] => {
                // No Excel 2007 layout overrides. The only supported option is member-property tips.
                seen[1] = true;
                write!(options, " showMemberPropertyTips=\"{}\"", *member_tips >> 6)?;
            }
            (0x1e, data) if style.is_none() => style = Some(pivot_style(data, styles)?),
            (0x01, [2 | 255, 0, 0, 0, 0, 0]) => (), // Functionality-level delimiters.
            (0xff, [0, 0, 0, 0, 0, 0]) => break,
            _ => bail!("UNSUPPORTED: extended PivotTable option {:#04x}", item[5]),
        }
    }
    Ok(style.unwrap_or_default())
}

fn pivot_style(data: &[u8], styles: &StyleRecords<'_>) -> Result<String> {
    ensure!(
        data.len() >= 10 && data[..6] == [0; 6],
        "invalid PivotTable table style record"
    );
    let flags = word(&data[6..]);
    let count = usize::from(word(&data[8..]));
    ensure!(
        flags & !0x7f == 0 && count <= 255 && data.len() == 10 + 2 * count,
        "invalid PivotTable table style flags or name length"
    );
    // Excel also emits a style-client record with no name for legacy
    // reports that have no named table style.
    if count == 0 && flags & 0x40 == 0 {
        return Ok(String::new());
    }
    let source = unicode(&data[10..], count, 1)?;
    let name = if flags & 0x40 != 0 {
        styles.default_pivot_style()?
    } else {
        source
    };
    let builtin = ["PivotStyleLight", "PivotStyleMedium", "PivotStyleDark"]
        .into_iter()
        .filter_map(|prefix| name.strip_prefix(prefix))
        .any(|index| {
            !index.starts_with('0')
                && index.bytes().all(|byte| byte.is_ascii_digit())
                && index.parse::<u8>().is_ok_and(|num| (1..=28).contains(&num))
        });
    ensure!(builtin, "UNSUPPORTED: custom PivotTable table style {name}");
    let mut xml = format!("<pivotTableStyleInfo name=\"{name}\"");
    for (bit, property) in [
        "showLastColumn",
        "showRowStripes",
        "showColStripes",
        "showRowHeaders",
        "showColHeaders",
    ]
    .into_iter()
    .enumerate()
    {
        write!(xml, " {property}=\"{}\"", (flags >> (bit + 1)) & 1)?;
    }
    xml.push_str("/>");
    Ok(xml)
}

fn check_axis_binding(records: &mut &[(u16, &[u8])], field: usize) -> Result<()> {
    let binding = take(records, 0x00b4)?;
    ensure!(
        binding.len() == 2 && usize::from(word(binding)) == field,
        "PivotTable axis field reference mismatch"
    );
    Ok(())
}

fn axis_items(
    raw: &[u8],
    count: usize,
    field: usize,
    items: &[Option<u16>],
    shared: &mut Vec<(usize, u16)>,
) -> Result<String> {
    let max = items
        .iter()
        .flatten()
        .copied()
        .max()
        .context("PivotTable axis field has no shared items")?;
    shared.push((field, max));
    ensure!(
        raw.len() == count * 10,
        "unsupported PivotTable axis line stride"
    );
    let mut xml = String::new();
    for (line, data) in raw.chunks_exact(10).enumerate() {
        ensure!(
            word(data) == 0 && word(&data[4..]) == 1,
            "unsupported PivotTable shared prefix or row line size"
        );
        let kind = word(&data[2..]);
        let flags = word(&data[6..]);
        let index = usize::from(word(&data[8..]));
        match (kind, flags) {
            (0, 0) if items.get(index).is_some_and(Option::is_some) => {
                write!(xml, "<i><x v=\"{index}\"/></i>")?;
            }
            (13, 0x0a00) if line + 1 == count => xml.push_str("<i t=\"grand\"><x/></i>"),
            _ => bail!("unsupported PivotTable row line type or item reference"),
        }
    }
    Ok(xml)
}

fn take<'a>(records: &mut &[(u16, &'a [u8])], expected: u16) -> Result<&'a [u8]> {
    let (&(kind, data), tail) = records
        .split_first()
        .context("missing PivotTable view record")?;
    ensure!(
        kind == expected,
        "expected PivotTable view record {expected:#06x}, found {kind:#06x}"
    );
    *records = tail;
    Ok(data)
}

fn take_string(bytes: &mut &[u8], count: usize) -> Result<String> {
    ensure!(
        (1..=255).contains(&count),
        "invalid PivotTable string length"
    );
    let (&encoding, raw) = bytes
        .split_first()
        .context("missing PivotTable string encoding")?;
    ensure!(encoding <= 1, "unsupported PivotTable string encoding");
    let (raw, rest) = raw
        .split_at_checked(count * (1 + usize::from(encoding)))
        .context("truncated PivotTable string")?;
    *bytes = rest;
    unicode(raw, count, encoding)
}

fn optional_caption(
    mut bytes: &[u8],
    count: u16,
    max: u16,
    allow_empty: bool,
) -> Result<Option<String>> {
    if count == u16::MAX {
        ensure!(bytes.is_empty(), "bytes after absent caption");
        return Ok(None);
    }
    ensure!(count <= max, "caption exceeds BIFF character limit");
    if count == 0 {
        ensure!(
            allow_empty && matches!(bytes, [0 | 1]),
            "invalid empty caption"
        );
        return Ok(Some(String::new()));
    }
    let caption = take_string(&mut bytes, usize::from(count))?;
    ensure!(bytes.is_empty(), "extra bytes after caption");
    Ok(Some(caption))
}

fn attribute(text: &str) -> Result<String> {
    Ok(escape_text(text)?
        .replace('"', "&quot;")
        .replace('\n', "&#10;")
        .replace('\r', "&#13;")
        .replace('\t', "&#9;"))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::biff::write_record;
    use std::io::{Cursor, Read, Write as _};
    use std::path::Path;

    #[test]
    fn row_and_column_view_matches_legacy_excel_record_layout() -> Result<()> {
        let name = "SamplePivot";
        let encode = |words: &[u16]| {
            words
                .iter()
                .flat_map(|word| word.to_le_bytes())
                .collect::<Vec<_>>()
        };
        let mut header = encode(&[
            2, 6, 4, 6, 3, 4, 5, 0, 0, 1, 65535, 3, 1, 1, 0, 1, 3, 2, 521, 1, 11, 4,
        ]);
        header.extend_from_slice(b"\0SamplePivot\0Data");
        let mut records = Vec::<(u16, Vec<u8>)>::new();
        for axis in [1, 2, 8] {
            records.push((
                0xb1,
                encode(&[axis, 1, 1, if axis == 8 { 0 } else { 3 }, 65535]),
            ));
            if axis != 8 {
                for words in [[0, 0, 0, 65535], [0, 0, 1, 65535], [1, 0, 65535, 65535]] {
                    records.push((0xb2, encode(&words)));
                }
            }
            records.push((
                0x100,
                encode(&[0x141e, 0x0a00, 65535, 65535, 0, 65535, 0, 0, 0, 0]),
            ));
        }
        records.push((0xb4, encode(&[0])));
        records.push((0xb4, encode(&[1])));
        records.push((
            0xc5,
            [encode(&[2, 0, 0, 0, 0, 0, 3]), b"\0Sum".to_vec()].concat(),
        ));
        let lines = [0, 0, 1, 0, 0, 0, 0, 1, 0, 1];
        records.push((
            0xb5,
            [encode(&lines), encode(&[0, 13, 1, 0x0a00, 0])].concat(),
        ));
        records.push((0xb5, encode(&lines)));
        records.push((
            0xf1,
            encode(&[
                0, 65535, 65535, 65535, 0, 0, 0, 0x200, 0x4f, 65535, 65535, 65535,
            ]),
        ));
        let tag = [
            encode(&[0x0802, 0, 1, 1, 0, 0, 4, 16, 11]),
            b"\0SamplePivot\x01\0".to_vec(),
        ]
        .concat();
        records.push((0x0802, tag));
        records.push((
            0x0810,
            [encode(&[0x0810, 0, 0, 0, 32, 0, 1, 0]), vec![0]].concat(),
        ));
        let mut identity = encode(&[0x0864, 0, 0, 11, 0, 0, 11]);
        identity.push(0);
        identity.extend_from_slice(name.as_bytes());
        records.push((0x0864, identity));
        for (subtype, value) in [
            (2, vec![2, 0x41, 0, 0, 0, 0]),
            (0x19, vec![0, 0, 0x40, 0, 0, 0]),
            (0x1e, vec![0, 0, 0, 0, 0, 0, 0x33, 0, 0, 0]),
            (1, vec![2, 0, 0, 0, 0, 0]),
            (1, vec![255, 0, 0, 0, 0, 0]),
            (255, vec![0; 6]),
        ] {
            records.push((0x0864, [vec![0x64, 8, 0, 0, 0, subtype], value].concat()));
        }
        let raw = records
            .iter()
            .map(|(id, value)| (*id, value.as_slice()))
            .collect::<Vec<_>>();
        let styles = StyleRecords::default();
        let actual = read_view(&header, &raw, &styles, &mut BTreeSet::new())?;
        assert_eq!(actual.shared_indexes, [(0, 1), (1, 1)]);
        for marker in [
            "<location ref=\"E3:G7\"",
            "<colFields count=\"1\"><field x=\"1\"/>",
            "<colItems count=\"2\">",
            "<i t=\"grand\"><x/></i>",
            "showMissing=\"1\"",
            "autoFormatId=\"1\"",
            "applyWidthHeightFormats=\"1\"",
            "updatedVersion=\"4\"",
        ] {
            assert!(actual.xml.contains(marker), "missing {marker}");
        }
        // Excel may populate the inactive AutoShow item-count byte even when
        // the AutoShow flag is clear. This value has no effect on the layout.
        {
            let extended = records
                .iter_mut()
                .find(|(kind, _)| *kind == 0x0100)
                .context("missing extended PivotTable field record")?;
            extended.1[2] = 0xa0;
            extended.1[3] = 0x0a;
        }
        let raw = records
            .iter()
            .map(|(id, value)| (*id, value.as_slice()))
            .collect::<Vec<_>>();
        let actual = read_view(&header, &raw, &styles, &mut BTreeSet::new())?;
        assert!(actual.xml.contains("<rowFields count=\"1\">"));
        // An active AutoShow flag is still rejected because its filter is not
        // represented by the generated OOXML pivot field.
        {
            let extended = records
                .iter_mut()
                .find(|(kind, _)| *kind == 0x0100)
                .context("missing extended PivotTable field record")?;
            extended.1[0..2].copy_from_slice(&(0x1c1eu16).to_le_bytes());
        }
        let raw = records
            .iter()
            .map(|(id, value)| (*id, value.as_slice()))
            .collect::<Vec<_>>();
        assert!(read_view(&header, &raw, &styles, &mut BTreeSet::new()).is_err());
        records.iter_mut().find(|(id, _)| *id == 0x0100).unwrap().1[0..2]
            .copy_from_slice(&(0x141eu16).to_le_bytes());
        records.iter_mut().find(|(id, _)| *id == 0x0802).unwrap().1[12] = 8;
        let raw = records
            .iter()
            .map(|(id, value)| (*id, value.as_slice()))
            .collect::<Vec<_>>();
        assert!(read_view(&header, &raw, &styles, &mut BTreeSet::new()).is_ok());
        records.iter_mut().find(|(id, _)| *id == 0x0802).unwrap().1[12] = u8::MAX;
        let raw = records
            .iter()
            .map(|(id, value)| (*id, value.as_slice()))
            .collect::<Vec<_>>();
        assert!(read_view(&header, &raw, &styles, &mut BTreeSet::new()).is_err());
        records.iter_mut().find(|(id, _)| *id == 0x0802).unwrap().1[12] = 4;
        {
            let extended = records
                .iter_mut()
                .find(|(kind, _)| *kind == 0x0100)
                .context("missing extended PivotTable field record")?;
            extended.1[0..2].copy_from_slice(&(0x141eu16).to_le_bytes());
            extended.1[2] = 0;
            extended.1[3] = 0x0a;
        }
        let data_record = records.iter().position(|(id, _)| *id == 0x00c5).unwrap();
        for (calculation, field, item, markers) in [
            (
                1u16,
                0u16,
                0x7ffb_u16,
                vec![
                    ("showDataAs", "difference"),
                    ("baseField", "0"),
                    ("baseItem", "1048828"),
                ],
            ),
            (
                2,
                1,
                0x7ffc,
                vec![
                    ("showDataAs", "percent"),
                    ("baseField", "1"),
                    ("baseItem", "1048829"),
                ],
            ),
            (
                3,
                0,
                1,
                vec![
                    ("showDataAs", "percentDiff"),
                    ("baseField", "0"),
                    ("baseItem", "1"),
                ],
            ),
            (
                4,
                1,
                u16::MAX,
                vec![("showDataAs", "runTotal"), ("baseField", "1")],
            ),
            (5, u16::MAX, u16::MAX, vec![("showDataAs", "percentOfRow")]),
            (6, 0, 0, vec![("showDataAs", "percentOfCol")]),
            (7, 0, 0, vec![("showDataAs", "percentOfTotal")]),
            (8, 0, 0, vec![("showDataAs", "index")]),
        ] {
            records[data_record].1[4..12].copy_from_slice(&encode(&[calculation, field, item, 10]));
            let raw = records
                .iter()
                .map(|(id, value)| (*id, value.as_slice()))
                .collect::<Vec<_>>();
            let view = read_view(&header, &raw, &styles, &mut BTreeSet::new())?;
            let doc = roxmltree::Document::parse(&view.xml)?;
            let data = doc
                .descendants()
                .find(|node| node.has_tag_name((SHEET_NS, "dataField")))
                .context("missing pivot data field")?;
            for (attribute, expected) in markers {
                assert_eq!(data.attribute(attribute), Some(expected));
            }
            assert_eq!(data.attribute("numFmtId"), Some("10"));
            assert_eq!(data.attribute("baseField").is_some(), calculation <= 4);
            assert_eq!(data.attribute("baseItem").is_some(), calculation <= 3);
        }
        for invalid in [
            [1, 2, 0, 0],   // Values field is not a row or column axis.
            [2, 0, 2, 0],   // This position is a default subtotal.
            [3, 1, 3, 0],   // Item index outside the list.
            [9, 0, 0, 0],   // Unknown display mode.
            [0, 0, 0, 164], // Custom number format has no source definition.
        ] {
            records[data_record].1[4..12].copy_from_slice(&encode(&invalid));
            let raw = records
                .iter()
                .map(|(id, value)| (*id, value.as_slice()))
                .collect::<Vec<_>>();
            assert!(read_view(&header, &raw, &styles, &mut BTreeSet::new()).is_err());
        }
        records[data_record].1[4..12].fill(0);
        check_page_filters(&header, records.clone(), &styles)?;
        check_table_styles(&header, records.clone())?;
        check_captions(&header, records.clone(), &styles)?;
        check_view_captions(&header, records.clone(), &styles)?;
        // Excel sets both non-data-affecting SXView9Save options for a normal
        // local PivotTable: no stencil drop zones and hide total annotations.
        // Preserve cache validity checks, and reject unknown future flags.
        records.iter_mut().find(|(id, _)| *id == 0x0802).unwrap().1[8..12]
            .copy_from_slice(&3u32.to_le_bytes());
        let raw = records
            .iter()
            .map(|(id, value)| (*id, value.as_slice()))
            .collect::<Vec<_>>();
        assert!(read_view(&header, &raw, &styles, &mut BTreeSet::new()).is_ok());
        records.iter_mut().find(|(id, _)| *id == 0x0802).unwrap().1[8..12]
            .copy_from_slice(&4u32.to_le_bytes());
        let raw = records
            .iter()
            .map(|(id, value)| (*id, value.as_slice()))
            .collect::<Vec<_>>();
        assert!(read_view(&header, &raw, &styles, &mut BTreeSet::new()).is_err());
        {
            let tag = records.iter_mut().find(|(id, _)| *id == 0x0802).unwrap();
            tag.1[8..12].fill(0);
            tag.1[6] |= 2; // A tag can invalidate an otherwise saved cache.
        }
        let raw = records
            .iter()
            .map(|(id, value)| (*id, value.as_slice()))
            .collect::<Vec<_>>();
        assert!(read_view(&header, &raw, &styles, &mut BTreeSet::new()).is_err());
        Ok(())
    }

    fn check_view_captions(
        header: &[u8],
        mut records: Vec<(u16, Vec<u8>)>,
        styles: &StyleRecords<'_>,
    ) -> Result<()> {
        let extras = records
            .iter()
            .position(|(kind, _)| *kind == 0x00f1)
            .context("missing test SXEx")?;
        let values = [
            (2, "errorCaption", "计算错误 & \"复核\""),
            (4, "missingCaption", "无数据\n待补充"),
            (6, "tag", "月度汇总"),
        ];
        for (offset, _, text) in values {
            let raw = &mut records[extras].1;
            raw[offset..offset + 2]
                .copy_from_slice(&u16::try_from(text.encode_utf16().count())?.to_le_bytes());
            raw.push(1);
            raw.extend(text.encode_utf16().flat_map(u16::to_le_bytes));
        }
        let read = |records: &[(u16, Vec<u8>)]| {
            let raw = records
                .iter()
                .map(|(kind, data)| (*kind, data.as_slice()))
                .collect::<Vec<_>>();
            read_view(header, &raw, styles, &mut BTreeSet::new())
        };
        let view = read(&records)?;
        let xml = roxmltree::Document::parse(&view.xml)?;
        let root = xml.root_element();
        assert_eq!(root.attribute("showError"), Some("0"));
        assert_eq!(root.attribute("showMissing"), Some("1"));
        for (_, attr, text) in values {
            assert_eq!(root.attribute(attr), Some(text));
        }
        records[extras].1[16] ^= 0x60;
        let changed = read(&records)?;
        let xml = roxmltree::Document::parse(&changed.xml)?;
        assert_eq!(xml.root_element().attribute("showError"), Some("1"));
        assert_eq!(xml.root_element().attribute("showMissing"), Some("0"));
        assert_eq!(
            xml.root_element().attribute("missingCaption"),
            Some(values[1].2)
        );

        records[extras].1.push(0);
        assert!(read(&records).is_err());
        let raw = &mut records[extras].1;
        raw.truncate(raw.len() - 2);
        assert!(read(&records).is_err());
        Ok(())
    }

    fn check_captions(
        header: &[u8],
        mut records: Vec<(u16, Vec<u8>)>,
        styles: &StyleRecords<'_>,
    ) -> Result<()> {
        let name = "地区 & \"区域\"";
        let item = "北区\n一组";
        let subtotal = "? 小计";
        for (index, offset, caption) in [(0, 8, name), (1, 6, item), (4, 10, subtotal)] {
            let raw = &mut records[index].1;
            raw[offset..offset + 2]
                .copy_from_slice(&u16::try_from(caption.encode_utf16().count())?.to_le_bytes());
            raw.push(1);
            raw.extend(caption.encode_utf16().flat_map(u16::to_le_bytes));
        }
        records[1].1[2] = 0x12; // Collapsed details and absent from current source.
        records[4].1[1] |= 0x40; // Print a page break between items.
        let read = |records: &[(u16, Vec<u8>)]| {
            let raw = records
                .iter()
                .map(|(kind, data)| (*kind, data.as_slice()))
                .collect::<Vec<_>>();
            read_view(header, &raw, styles, &mut BTreeSet::new())
        };
        let view = read(&records)?;
        assert_eq!(view.field_captions[0].as_deref(), Some(name));
        let doc = roxmltree::Document::parse(&view.xml)?;
        let field = doc
            .descendants()
            .find(|node| node.has_tag_name((SHEET_NS, "pivotField")))
            .unwrap();
        assert_eq!(field.attribute("name"), Some(name));
        assert_eq!(field.attribute("subtotalCaption"), Some(subtotal));
        assert_eq!(field.attribute("insertPageBreak"), Some("1"));
        let first = field
            .descendants()
            .find(|node| node.has_tag_name((SHEET_NS, "item")))
            .unwrap();
        assert_eq!(first.attribute("n"), Some(item));
        assert_eq!(first.attribute("x"), Some("0"));
        assert_eq!(first.attribute("sd"), Some("0"));
        assert_eq!(first.attribute("m"), Some("1"));
        assert_eq!(first.attribute("h"), Some("0"));
        assert_eq!(view.shared_indexes, [(0, 1), (1, 1)]);

        records[1].1[2] |= 8; // Calculated item has no migrated definition.
        assert!(read(&records).is_err());
        records[1].1[2] &= !8;
        records[2].1[4] = 0;
        assert!(read(&records)
            .err()
            .context("reused cache index was accepted")?
            .to_string()
            .contains("duplicate cache index"));
        records[2].1[4] = 1;

        let duplicate = records[1].1[6..].to_vec();
        records[2].1.truncate(6);
        records[2].1.extend(duplicate);
        assert!(read(&records).is_err());
        records[2].1.truncate(6);
        records[2].1.extend(u16::MAX.to_le_bytes());
        records[0].1.pop();
        assert!(read(&records).is_err());
        Ok(())
    }

    fn check_table_styles(header: &[u8], mut records: Vec<(u16, Vec<u8>)>) -> Result<()> {
        let default_name = "PivotStyleDark8";
        let mut workbook_record = vec![0; 20];
        workbook_record[..2].copy_from_slice(&0x088eu16.to_le_bytes());
        workbook_record[12..16].copy_from_slice(&144u32.to_le_bytes());
        workbook_record[18..20].copy_from_slice(&u16::try_from(default_name.len())?.to_le_bytes());
        workbook_record.extend(default_name.encode_utf16().flat_map(u16::to_le_bytes));
        let mut styles = StyleRecords::default();
        styles.read(0x088e, &workbook_record, &mut BTreeSet::new())?;
        let style_record = |name: &str, flags: u16| {
            let mut raw = vec![0x64, 8, 0, 0, 0, 0x1e];
            raw.extend([0; 6]);
            raw.extend(flags.to_le_bytes());
            raw.extend(
                u16::try_from(name.encode_utf16().count())
                    .unwrap()
                    .to_le_bytes(),
            );
            raw.extend(name.encode_utf16().flat_map(u16::to_le_bytes));
            raw
        };
        let position = records
            .iter()
            .position(|(kind, bytes)| *kind == 0x0864 && bytes[5] == 0x1e)
            .context("missing test PivotTable style record")?;
        let read = |records: &[(u16, Vec<u8>)]| {
            let raw = records
                .iter()
                .map(|(kind, data)| (*kind, data.as_slice()))
                .collect::<Vec<_>>();
            read_view(header, &raw, &styles, &mut BTreeSet::new())
        };
        for (source, flags, expected) in [
            ("PivotStyleLight16", 0x36, "PivotStyleLight16"),
            ("PivotStyleMedium28", 0x76, default_name),
        ] {
            records[position].1 = style_record(source, flags);
            let view = read(&records)?;
            let doc = roxmltree::Document::parse(&view.xml)?;
            let style = doc
                .root_element()
                .children()
                .filter(|node| node.is_element())
                .last()
                .context("missing style XML")?;
            assert!(style.has_tag_name((SHEET_NS, "pivotTableStyleInfo")));
            assert_eq!(style.attribute("name"), Some(expected));
            for key in [
                "showLastColumn",
                "showRowStripes",
                "showRowHeaders",
                "showColHeaders",
            ] {
                assert_eq!(style.attribute(key), Some("1"));
            }
            assert_eq!(style.attribute("showColStripes"), Some("0"));
        }
        records[position].1 = style_record("CustomAnnualPivot", 0x36);
        assert!(read(&records).is_err());
        records[position].1 = style_record("PivotStyleLight29", 0x36);
        assert!(read(&records).is_err());
        records[position].1 = style_record("PivotStyleLight16", 0x36);
        records[position].1.pop();
        assert!(read(&records).is_err());
        records[position].1 = style_record("PivotStyleLight16", 0x36);
        records.insert(position, records[position].clone());
        assert!(read(&records).is_err());
        Ok(())
    }

    fn check_page_filters(
        header: &[u8],
        mut records: Vec<(u16, Vec<u8>)>,
        styles: &StyleRecords<'_>,
    ) -> Result<()> {
        let mut header = header.to_vec();
        header[22] = 5; // SxView.cDim.
        header[28] = 2; // SxView.cDimPg.
        records.insert(0, (VIEW, header));
        let axis_start = records
            .iter()
            .position(|(kind, _)| *kind == 0x00b4)
            .unwrap();
        let extended_field = records[5].clone();
        assert_eq!(extended_field.0, 0x0100);
        let mut fields = Vec::new();
        for _ in 0..2 {
            fields.push((0x00b1, vec![4, 0, 1, 0, 1, 0, 4, 0, 255, 255]));
            fields.push((0x00b2, vec![0, 0, 0, 0, 2, 0, 255, 255]));
            fields.push((0x00b2, vec![0, 0, 0, 0, 1, 0, 255, 255]));
            fields.push((0x00b2, vec![0, 0, 0, 0, 0, 0, 255, 255]));
            fields.push((0x00b2, vec![1, 0, 0, 0, 255, 255, 255, 255]));
            fields.push(extended_field.clone());
        }
        records.splice(axis_start..axis_start, fields);
        let page_start = records
            .iter()
            .position(|(kind, _)| *kind == 0x00c5)
            .unwrap();
        // Page display order is field 4 and then 3. Field 4 selects its
        // first view item, which refers to shared cache item 2.
        records.insert(
            page_start,
            (0x00b6, vec![4, 0, 0, 0, 7, 0, 3, 0, 0xfd, 0x7f, 8, 0]),
        );
        let extras = &mut records
            .iter_mut()
            .find(|(kind, _)| *kind == 0x00f1)
            .unwrap()
            .1;
        extras[10] = 1;
        extras[12] = 2;
        extras[14] = 5; // Over, then down, wrapping after two fields.
        for id in [7, 8] {
            let mut object = vec![0; 22];
            object[..10].copy_from_slice(&[0x15, 0, 0x12, 0, 0x14, 0, id, 0, 0, 1]);
            object.extend_from_slice(&[
                0x13, 0, 18, 0, 0, 0, 0, 0, 0, 0, 1, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
            ]);
            records.push((0x005d, object));
        }
        let read = |records: &[(u16, Vec<u8>)]| {
            let raw = records
                .iter()
                .map(|(kind, data)| (*kind, data.as_slice()))
                .collect::<Vec<_>>();
            let mut first_error = None;
            let views = read_views(&raw, styles, |_, error| {
                first_error.get_or_insert(error);
            })?;
            match first_error {
                Some(error) => Err(error),
                None => Ok(views),
            }
        };
        let mut mixed = vec![(VIEW, &[0][..])];
        mixed.extend(records.iter().map(|(kind, data)| (*kind, data.as_slice())));
        let mut rejected = Vec::new();
        let views = read_views(&mixed, styles, |index, _| rejected.push(index))?;
        assert_eq!(rejected, [0]);
        assert_eq!(views.len(), 1);
        let mut views = read(&records)?;
        let view = views.pop().context("missing page-filter view")?;
        assert_eq!(
            view.shared_indexes[..6],
            [(4, 2), (4, 1), (4, 0), (3, 2), (3, 1), (3, 0)]
        );
        assert!(view.xml.contains(r#"<pageFields count="2"><pageField fld="4" item="0"/><pageField fld="3"/></pageFields>"#));
        assert!(view.xml.contains(r#"rowPageCount="1" colPageCount="2""#));
        assert!(view.xml.contains(r#"pageOverThenDown="1" pageWrap="2""#));
        assert_eq!(view.xml.matches(r#"axis="axisPage""#).count(), 2);

        records[page_start].1[2] = 3;
        assert!(read(&records)
            .err()
            .context("subtotal was accepted as a page filter")?
            .to_string()
            .contains("invalid PivotTable page filter item"));
        records[page_start].1[2] = 0;
        records[axis_start + 7].1[2] = 0x10; // Field 4 retains a missing selected item.
        let missing = read(&records)?
            .pop()
            .context("missing selected item view")?;
        assert!(missing.xml.contains(r#"<pageField fld="4" item="0"/>"#));
        assert!(missing.xml.contains(r#"<item x="2" h="0" m="1"/>"#));
        assert!(!missing.xml.contains(r#"multipleItemSelectionAllowed="1""#));
        let last = records.last_mut().unwrap();
        last.1[33] = 3; // An AutoFilter dropdown has the same object type.
        assert!(read(&records).is_err());
        records.last_mut().unwrap().1[33] = 1;

        records[axis_start + 1].1[2] = 1; // Field 3 hides shared item 2.
        let multi = read(&records)?
            .pop()
            .context("missing multi-selection view")?;
        assert!(multi.xml.contains(r#"subtotalHiddenItems="0""#));
        assert_eq!(
            multi
                .xml
                .matches(r#"multipleItemSelectionAllowed="1""#)
                .count(),
            1
        );
        assert!(multi
            .xml
            .contains(r#"<item x="2" h="1"/><item x="1" h="0"/><item x="0" h="0"/>"#));
        assert!(multi.xml.contains(r#"<pageField fld="3"/>"#));
        let extras = records
            .iter()
            .position(|(kind, _)| *kind == 0x00f1)
            .unwrap();
        records[extras].1[16] |= 0x80;
        assert!(read(&records).is_err());
        records[extras].1[16] &= !0x80;
        records[page_start].1[8..10].copy_from_slice(&1u16.to_le_bytes());
        assert!(read(&records).is_err());
        records[page_start].1[8..10].copy_from_slice(&0x7ffdu16.to_le_bytes());
        records[axis_start + 2].1[2] = 1;
        records[axis_start + 3].1[2] = 1;
        assert!(read(&records).is_err());
        Ok(())
    }

    #[test]
    fn extended_workbook_packages_view_cache_and_worksheet_relationships() -> Result<()> {
        let mut cache = Vec::new();
        let mut cache_header = [0; 20];
        cache_header[0] = 2;
        cache_header[4] = 9;
        cache_header[6] = 0x21;
        cache_header[10] = 2;
        cache_header[12] = 2;
        cache_header[14] = 2;
        cache_header[16] = 1;
        cache_header[18..20].fill(255);
        write_record(&mut cache, 0x00c6, &cache_header)?;
        write_record(&mut cache, 0x0122, &[0; 12])?;
        for (indexed, name) in [(true, "Code"), (false, "Amount")] {
            let mut field = vec![0; 14];
            field[0] = u8::from(indexed);
            field[12] = if indexed { 2 } else { 0 };
            field.extend_from_slice(&u16::try_from(name.len())?.to_le_bytes());
            field.push(0);
            field.extend_from_slice(name.as_bytes());
            write_record(&mut cache, 0x00c7, &field)?;
            write_record(&mut cache, 0x01bb, &[0; 2])?;
            if indexed {
                write_record(&mut cache, 0x00cd, b"\x03\0\x00001")?;
                write_record(&mut cache, 0x00cd, b"\x03\0\x00002")?;
            }
        }
        for (index, value) in [(0, 3_f64), (1, 4_f64)] {
            write_record(&mut cache, 0x00c8, &[index])?;
            write_record(&mut cache, 0x00c9, &value.to_le_bytes())?;
        }
        write_record(&mut cache, 0x000a, &[])?;

        let mut workbook = Vec::new();
        let mut bof = [0; 16];
        bof[..4].copy_from_slice(&[0, 6, 5, 0]);
        write_record(&mut workbook, 0x0809, &bof)?;
        write_record(
            &mut workbook,
            0x0031,
            b"\xdc\0\0\0\xff\x7f\x90\x01\0\0\0\x02\0\0\x05\0Arial",
        )?;
        for (id, code) in [(164u16, "0.000"), (171u16, "0.0000")] {
            let mut format = id.to_le_bytes().to_vec();
            format.extend_from_slice(&u16::try_from(code.len())?.to_le_bytes());
            format.push(0);
            format.extend_from_slice(code.as_bytes());
            write_record(&mut workbook, 0x041e, &format)?;
        }
        write_record(&mut workbook, 0x00e0, &[0; 20])?;
        let mut xf = [0; 20];
        xf[2] = 164;
        write_record(&mut workbook, 0x00e0, &xf)?;
        write_record(&mut workbook, 0x00d5, &[9, 0])?;
        write_record(&mut workbook, 0x00e3, &[1, 0])?;
        write_record(&mut workbook, 0x0051, b"\0\0\x02\0\0\x01\x05\0\0\x02Data\0")?;
        let bounds = workbook.len() + 4;
        write_record(&mut workbook, 0x0085, b"\0\0\0\0\0\0\x04\0Data")?;
        write_record(&mut workbook, 0x000a, &[])?;
        let sheet = u32::try_from(workbook.len())?;
        workbook[bounds..bounds + 4].copy_from_slice(&sheet.to_le_bytes());
        bof[2] = 0x10;
        write_record(&mut workbook, 0x0809, &bof)?;
        for (row, col, value) in [
            (0, 0, "Code"),
            (0, 1, "Amount"),
            (1, 0, "001"),
            (2, 0, "002"),
            (1, 3, "001"),
            (2, 3, "002"),
        ] {
            let mut cell = [row, 0, col, 0, 0, 0, u8::try_from(value.len())?, 0, 0].to_vec();
            cell.extend_from_slice(value.as_bytes());
            write_record(&mut workbook, 0x0204, &cell)?;
        }
        for (row, col, value) in [(1, 1, 3_f64), (2, 1, 4_f64), (1, 4, 3_f64), (2, 4, 4_f64)] {
            let mut cell = [row, 0, col, 0, u8::from(col == 1), 0].to_vec();
            cell.extend_from_slice(&value.to_le_bytes());
            write_record(&mut workbook, 0x0203, &cell)?;
        }
        let mut header = [
            0u16, 2, 3, 4, 1, 1, 4, 0, 0, 2, 0xffff, 2, 1, 0, 0, 1, 2, 1, 0, 0, 7, 4,
        ]
        .into_iter()
        .flat_map(u16::to_le_bytes)
        .collect::<Vec<_>>();
        header.extend_from_slice(b"\0Summary\0Data");
        write_record(&mut workbook, VIEW, &header)?;
        for axis in [1, 8] {
            let count = if axis == 1 { 2 } else { 0 };
            let mut field = vec![axis, 0, 0, 0, 0, 0, count, 0, 255, 255];
            if axis == 1 {
                field[8..10].copy_from_slice(&6u16.to_le_bytes());
                field.extend_from_slice(b"\0Region");
            }
            write_record(&mut workbook, 0x00b1, &field)?;
            for i in 0..count {
                write_record(&mut workbook, 0x00b2, &[0, 0, 0, 0, i, 0, 255, 255])?;
            }
            let mut ext = [0; 20];
            ext[0] = 0x1e;
            ext[4..8].fill(255);
            ext[10..12].fill(255);
            write_record(&mut workbook, 0x0100, &ext)?;
        }
        write_record(&mut workbook, 0x00b4, &[0, 0])?;
        write_record(
            &mut workbook,
            0x00c5,
            b"\x01\0\0\0\0\0\0\0\0\0\xab\0\x03\0\0Sum",
        )?;
        write_record(
            &mut workbook,
            0x00b5,
            &[0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 1, 0],
        )?;
        write_record(&mut workbook, 0x00b5, &[0; 8])?;
        let mut extras = [0; 24];
        extras[2..8].fill(255);
        extras[16] = 0x0f;
        extras[18..].fill(255);
        write_record(&mut workbook, 0x00f1, &extras)?;
        write_record(&mut workbook, 0x000a, &[])?;
        let pack = |workbook: &[u8]| -> Result<Vec<u8>> {
            let mut source =
                cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))?;
            source.create_stream("/Workbook")?.write_all(workbook)?;
            source.create_storage("/_SX_DB_CUR")?;
            source
                .create_stream("/_SX_DB_CUR/0009")?
                .write_all(&cache)?;
            source.flush()?;
            Ok(source.into_inner().into_inner())
        };
        let source = pack(&workbook)?;
        let (bytes, _) = crate::convert(
            &source,
            Path::new("input.xls"),
            Path::new("output.xlsx"),
            true,
        )?;
        let mut zip = zip::ZipArchive::new(Cursor::new(bytes))?;
        for (part, expected) in [
            ("xl/workbook.xml", "<pivotCache "),
            (
                "xl/_rels/workbook.xml.rels",
                "pivotCache/pivotCacheDefinition1.xml",
            ),
            (
                "xl/worksheets/_rels/sheet1.xml.rels",
                "../pivotTables/pivotTable1.xml",
            ),
            ("xl/pivotTables/pivotTable1.xml", "<location ref=\"D1:E3\""),
            ("xl/pivotTables/pivotTable1.xml", "name=\"Region\""),
            (
                "xl/pivotTables/pivotTable1.xml",
                "<dataField numFmtId=\"165\"",
            ),
            ("xl/styles.xml", "numFmtId=\"164\" formatCode=\"0.000\""),
            ("xl/styles.xml", "numFmtId=\"165\" formatCode=\"0.0000\""),
            (
                "xl/pivotTables/_rels/pivotTable1.xml.rels",
                "../pivotCache/pivotCacheDefinition1.xml",
            ),
            (
                "xl/pivotCache/pivotCacheDefinition1.xml",
                "<worksheetSource ref=\"A1:B3\" sheet=\"Data\"",
            ),
            (
                "xl/pivotCache/pivotCacheDefinition1.xml",
                "<cacheField name=\"Code\"",
            ),
            (
                "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels",
                "pivotCacheRecords1.xml",
            ),
            (
                "xl/pivotCache/pivotCacheRecords1.xml",
                "<r><x v=\"1\"/><n v=\"4\"/></r>",
            ),
            ("[Content_Types].xml", "spreadsheetml.pivotTable+xml"),
        ] {
            let mut xml = String::new();
            zip.by_name(part)?.read_to_string(&mut xml)?;
            assert!(xml.contains(expected), "{part}: missing {expected}");
        }
        let at = workbook
            .windows(6)
            .position(|window| window == b"Region")
            .context("missing test caption")?;
        workbook[at..at + 6].copy_from_slice(b"amount");
        let collision = pack(&workbook)?;
        let (copy, notices) = crate::convert(
            &collision,
            Path::new("input.xls"),
            Path::new("output.xlsx"),
            true,
        )?;
        assert!(notices
            .iter()
            .any(|notice| notice.contains("duplicate PivotTable field caption")));
        let zip = zip::ZipArchive::new(Cursor::new(copy))?;
        assert!(!zip
            .file_names()
            .any(|name| name.starts_with("xl/pivotTables/")));
        Ok(())
    }
}
