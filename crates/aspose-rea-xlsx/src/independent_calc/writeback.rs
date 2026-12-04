use super::{
    formula_content, formulatext, rich_error, Calculation, CalculationError,
    Position, Value,
};
use crate::{
    cell_range_reference, closing_tag_start, element_prefix, escape_text,
    formula_cache_value_markup, part_text, rebuild_dimension, replace_markup, start_tag_end,
    update_start_tag, validate_error_token, CellCoord, XlsxEditor, MAIN_NS,
};
use anyhow::{bail, ensure, Context, Result};
use roxmltree::{Document, Node};
use std::{
    borrow::Cow,
    collections::{btree_map::Entry, BTreeMap, BTreeSet},
    fs,
    io::{self, Cursor, Seek, Write},
    ops::Range,
    path::Path,
};
use zip::{write::SimpleFileOptions, ZipArchive, ZipWriter};

/// Recalculate supported formulas and publish a same-format XLSX or XLSM copy.
/// The destination must be absent and its filesystem must support hard links.
pub fn recalculate_copy(input: &Path, output: &Path) -> Result<usize> {
    let input_ext = input.extension().and_then(|ext| ext.to_str());
    let output_ext = output.extension().and_then(|ext| ext.to_str());
    ensure!(
        input_ext.zip(output_ext).is_some_and(|(input_ext, output_ext)| {
            (input_ext.eq_ignore_ascii_case("xlsx") || input_ext.eq_ignore_ascii_case("xlsm"))
                && input_ext.eq_ignore_ascii_case(output_ext)
        }),
        "recalculation requires matching .xlsx or .xlsm input and output extensions"
    );
    match fs::symlink_metadata(output) {
        Ok(_) => bail!(
            "recalculation destination already exists: {}",
            output.display()
        ),
        Err(error) if error.kind() == io::ErrorKind::NotFound => {}
        Err(error) => return Err(error).context("check recalculation destination"),
    }

    let snapshot = fs::read(input).with_context(|| format!("read {}", input.display()))?;
    let editor = XlsxEditor::read_archive(Some(input.to_path_buf()), Cursor::new(&snapshot), None)?;
    let mut calc = Calculation::from_archive(&snapshot, &editor)?;
    for sheet in calc.sheets.iter() {
        ensure!(
            sheet.excluded.is_empty(),
            "unsupported grouped formula on worksheet {:?}",
            sheet.name
        );
    }
    calc.settle_iterations()?;
    calc.refresh_dynamic_layout()?;

    let mut parts = rich_error::PackageEdits::default();
    if !calc.repaired_parts.is_empty() {
        let mut relationships = Vec::new();
        parts.remove_chain = editor.prepare_calculation_chain_removal(&mut relationships)?;
        parts.replace.extend(relationships);
    }
    let mut spill_index = None;
    let mut count = 0;
    for (sheet_index, info) in editor.sheets().iter().enumerate() {
        let repaired = calc.repaired_parts.remove(&info.part);
        let formulas: Vec<_> = calc.sheets[sheet_index].formulas.keys().copied().collect();
        let addresses = (sheet_index, (1, 1))..=(sheet_index, (1_048_576, 16_384));
        let table_members: BTreeSet<_> = calc
            .tables
            .members
            .range(addresses.clone())
            .map(|(address, _)| address.1)
            .collect();
        let fixed_members: BTreeMap<_, _> = calc
            .dynamic
            .legacy
            .members
            .range(addresses.clone())
            .map(|(address, member)| (address.1, member.anchor == *address))
            .collect();
        if formulas.is_empty() && table_members.is_empty() && fixed_members.is_empty() {
            if let Some(repaired) = repaired {
                parts.replace.insert(info.part.clone(), repaired);
            }
            continue;
        }
        let mut spill = SpillCells::default();
        for (&address, &anchor) in calc.dynamic.members.range(addresses.clone()) {
            spill.current.insert(address.1, anchor == address);
            if anchor == address {
                let shape = calc.dynamic.result_shape(anchor)?;
                if shape != calc.dynamic.anchors[&anchor] {
                    let (row, col) = address.1;
                    spill.refs.insert(
                        address.1,
                        cell_range_reference(
                            CellCoord { row, col },
                            CellCoord {
                                row: row + shape.0 as u32 - 1,
                                col: col + shape.1 as u32 - 1,
                            },
                        ),
                    );
                }
            }
        }
        spill.original.extend(
            calc.dynamic
                .original
                .range(addresses.clone())
                .map(|(address, _)| address.1),
        );
        spill.original_errors.extend(
            calc.dynamic
                .original_errors
                .range(addresses.clone())
                .map(|address| address.1),
        );
        spill.inactive_markers.extend(
            calc.dynamic
                .inactive_markers
                .range(addresses.clone())
                .map(|address| address.1),
        );
        spill.skipped.extend(
            calc.cell_order
                .skipped_cells
                .range(addresses)
                .map(|address| address.1),
        );
        let mut values = formulas
            .into_iter()
            .chain(table_members.iter().copied())
            .chain(
                spill
                    .current
                    .iter()
                    .filter_map(|(&position, &is_anchor)| (!is_anchor).then_some(position)),
            )
            .map(|position| Ok((position, calc.cell((sheet_index, position), 0)?)))
            .collect::<Result<BTreeMap<_, _>>>()?;
        for &position in fixed_members.keys() {
            ensure!(
                !table_members.contains(&position)
                    && !spill.current.contains_key(&position)
                    && !spill.original.contains(&position),
                "legacy array overlaps another grouped result at {}",
                CellCoord {
                    row: position.0,
                    col: position.1
                }
                .reference()
            );
            let value = match values.entry(position) {
                Entry::Occupied(value) => value.into_mut(),
                Entry::Vacant(value) => value.insert(calc.cell((sheet_index, position), 0)?),
            };
            ensure!(
                !is_spill_error(value),
                "legacy array cache requires an unsupported rich error at {}",
                CellCoord {
                    row: position.0,
                    col: position.1
                }
                .reference()
            );
        }
        if spill_index.is_none() && values.values().any(is_spill_error) {
            let (index, metadata) = rich_error::write_spill(&editor)?;
            spill_index = Some(index);
            parts.replace.extend(metadata.replace);
            parts.add.extend(metadata.add);
        }
        spill.error_index = spill_index;
        count += values.len();
        let publish_repair = repaired.is_some();
        let xml = match repaired {
            Some(xml) => xml,
            None => part_text(&editor.parts, &info.part)?,
        };
        let updated = update_caches(&xml, values, &spill, &table_members, &fixed_members)
            .with_context(|| format!("write caches for worksheet {:?}", info.name))?;
        if publish_repair || updated != xml {
            parts.replace.insert(info.part.clone(), updated);
        }
    }

    publish(&snapshot, parts, output)?;
    Ok(count)
}

#[derive(Default)]
struct SpillCells {
    current: BTreeMap<Position, bool>,
    original: BTreeSet<Position>,
    refs: BTreeMap<Position, String>,
    original_errors: BTreeSet<Position>,
    inactive_markers: BTreeSet<Position>,
    skipped: BTreeSet<Position>,
    error_index: Option<usize>,
}

fn is_spill_error(value: &Value) -> bool {
    matches!(value, Value::Error(CalculationError::Spill))
}

fn update_caches(
    xml: &str,
    mut values: BTreeMap<Position, Value>,
    spill: &SpillCells,
    table_members: &BTreeSet<Position>,
    fixed_members: &BTreeMap<Position, bool>,
) -> Result<String> {
    let doc = Document::parse(xml)?;
    let mut edits = Vec::new();
    for cell in doc
        .root_element()
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "sheetData")))
        .flat_map(|data| {
            data.children()
                .filter(|row| row.has_tag_name((MAIN_NS, "row")))
        })
        .flat_map(|row| {
            row.children()
                .filter(|cell| cell.has_tag_name((MAIN_NS, "c")))
        })
    {
        let mut formulas = cell
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "f")));
        let formula = formulas.next();
        if formula.is_none()
            && ((spill.current.is_empty() && table_members.is_empty() && fixed_members.is_empty())
                || cell.attribute("r").is_none())
        {
            continue;
        }
        let address =
            CellCoord::parse(cell.attribute("r").context("formula cell has no address")?)?;
        let position = (address.row, address.col);
        let dynamic = spill.current.get(&position).copied();
        let fixed = fixed_members.get(&position).copied();
        let present = spill.original.contains(&position);
        let old_error = spill.original_errors.contains(&position);
        let marker = formula.filter(|&f| present && super::dynamic::is_member_marker(cell, f));
        if dynamic.is_none()
            && fixed.is_none()
            && !present
            && (spill.skipped.contains(&position) || spill.inactive_markers.contains(&position))
        {
            values.remove(&position);
            continue;
        }
        if dynamic.is_none() && present {
            let cache = spill_cache(cell, old_error, marker)?;
            if cell
                .attributes()
                .all(|attr| attr.namespace().is_none() && matches!(attr.name(), "r" | "t" | "vm"))
                && !cell
                    .children()
                    .any(|node| node.is_comment() || node.is_pi())
            {
                edits.push((cell.range(), String::new()));
            } else {
                let start = cell.range().start;
                let tag = start..start_tag_end(xml, start)?;
                edits.push((
                    tag.clone(),
                    update_start_tag(
                        &xml[tag],
                        &BTreeMap::new(),
                        &BTreeSet::from(["t".to_owned(), "vm".to_owned()]),
                    )?,
                ));
                if let Some(cache) = cache {
                    edits.push((cache.range(), String::new()));
                }
                if let Some(marker) = marker {
                    edits.push((marker.range(), String::new()));
                }
            }
            continue;
        }
        if formula.is_none()
            && dynamic.is_none()
            && fixed.is_none()
            && !table_members.contains(&position)
        {
            continue;
        }
        let expected_layout = match dynamic {
            Some(true) => {
                formula.is_some_and(|f| f.attribute("t") == Some("array"))
                    && cell.attribute("cm").is_some()
            }
            Some(false) => {
                let cache = spill_cache(cell, old_error, marker)?;
                ensure!(
                    present || (cache.is_none() && matches!(cell.attribute("t"), None | Some("n"))),
                    "dynamic array spill is blocked at {}",
                    address.reference()
                );
                true
            }
            None => {
                cell.attribute("cm").is_none()
                    && match fixed {
                        Some(true) => formula.is_some_and(|f| f.attribute("t") == Some("array")),
                        Some(false) => formula.is_none(),
                        None => true,
                    }
            }
        };
        let value = values
            .remove(&position)
            .context("formula cell missing a calculated result")?;
        let mut caches = cell
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "v")));
        let cache = caches.next();
        ensure!(
            formulas.next().is_none()
                && caches.next().is_none()
                && expected_layout
                && (cell.attribute("vm").is_none() || old_error)
                && !cell
                    .children()
                    .any(|node| node.has_tag_name((MAIN_NS, "is"))),
            "unsupported cache layout at {}",
            address.reference()
        );

        let mut formula_attrs = BTreeMap::new();
        if let Some(reference) = spill.refs.get(&position) {
            formula_attrs.insert("ref".to_owned(), reference.clone());
        }
        if dynamic == Some(true) && is_spill_error(&value) {
            formula_attrs.insert("ca".to_owned(), "1".to_owned());
            formula_attrs.insert("aca".to_owned(), "1".to_owned());
        }
        if !formula_attrs.is_empty() {
            let start = formula
                .context("spill anchor has no formula")?
                .range()
                .start;
            let tag = start..start_tag_end(xml, start)?;
            edits.push((
                tag.clone(),
                update_start_tag(&xml[tag], &formula_attrs, &BTreeSet::new())?,
            ));
        }
        if let Some(formula) = formula.filter(|_| fixed.is_none()) {
            add_formulatext_prefixes(xml, formula, &mut edits);
        }
        let mut prefix = element_prefix(xml, cell)?;
        if !prefix.is_empty() {
            prefix.push(':');
        }
        let value_meta = if is_spill_error(&value) {
            Some(
                spill
                    .error_index
                    .context("spill error has no metadata index")?
                    .to_string(),
            )
        } else {
            None
        };
        let Some((kind, replacement)) = cache_markup(&prefix, value)? else {
            if fixed.is_some() {
                if let Some(cache) = cache {
                    edits.push((cache.range(), String::new()));
                }
                if let Some(kind) = cell.attribute_node("t").filter(|t| t.value() != "n") {
                    edits.push((kind.range(), String::new()));
                }
            }
            continue;
        };
        let mut attrs = if cell.attribute("t").unwrap_or("n") != kind {
            BTreeMap::from([("t".to_owned(), kind.to_owned())])
        } else {
            BTreeMap::new()
        };
        let mut removals = BTreeSet::new();
        if let Some(index) = value_meta {
            attrs.insert("vm".to_owned(), index);
        } else if old_error {
            removals.insert("vm".to_owned());
        }
        let range = match (cache, formula) {
            (Some(value), _) => value.range(),
            (None, Some(formula)) => formula.range().end..formula.range().end,
            (None, None) => {
                let range = cell.range();
                let start = start_tag_end(xml, range.start)?;
                if xml[range.start..start].ends_with("/>") {
                    let markup =
                        replace_markup(&xml[range.clone()], &replacement, &attrs, &removals)?;
                    edits.push((range, markup));
                    continue;
                }
                start..start
            }
        };
        if !attrs.is_empty() || !removals.is_empty() {
            let start = cell.range().start;
            let tag = start..start_tag_end(xml, start)?;
            edits.push((tag.clone(), update_start_tag(&xml[tag], &attrs, &removals)?));
        }
        edits.push((range, replacement));
    }
    ensure!(
        values
            .keys()
            .all(|position| table_members.contains(position)
                || fixed_members.get(position) == Some(&false)
                || (spill.current.get(position) == Some(&false)
                    && !spill.original.contains(position))),
        "calculated cells missing from worksheet XML"
    );
    let mut updated = xml.to_owned();
    edits.sort_unstable_by_key(|(range, _)| (range.start, range.end));
    for (range, replacement) in edits.into_iter().rev() {
        updated.replace_range(range, &replacement);
    }
    let mut relocations = BTreeMap::<u32, BTreeSet<u32>>::new();
    for &(row, col) in &spill.skipped {
        if spill.current.get(&(row, col)) == Some(&false) {
            relocations.entry(row).or_default().insert(col);
        }
    }
    values.retain(|position, value| {
        fixed_members.get(position) != Some(&false) || !matches!(value, Value::Blank)
    });
    let added_group_members = values
        .keys()
        .any(|position| table_members.contains(position) || fixed_members.contains_key(position));
    if !values.is_empty() || !relocations.is_empty() {
        updated = place_calculated_cells(&updated, values, relocations, spill.error_index)?;
    }
    if added_group_members || !spill.refs.is_empty() {
        updated = rebuild_dimension(&updated, true)?;
    }
    Ok(updated)
}

fn add_formulatext_prefixes(
    xml: &str,
    formula: Node<'_, '_>,
    edits: &mut Vec<(Range<usize>, String)>,
) {
    let mut content = formula.children().filter(|child| child.is_text());
    let Some(first) = content.next() else {
        return;
    };
    let text = if content.next().is_none() {
        Cow::Borrowed(first.text().expect("formula text node"))
    } else {
        Cow::Owned(formula_content(formula))
    };
    let mut starts = formulatext::formulatext_calls(&text)
        .filter_map(|(span, prefixed)| (!prefixed).then_some(span.start))
        .peekable();
    if starts.peek().is_none() {
        return;
    }
    let mut offset = 0;
    for node in formula.children().filter(|child| child.is_text()) {
        let value = node.text().expect("formula text node");
        let end = offset + value.len();
        let range = node.range();
        if &xml[range.clone()] == value {
            while let Some(start) = starts.next_if(|start| *start < end) {
                let at = range.start + start - offset;
                edits.push((at..at, "_xlfn.".to_owned()));
            }
        } else if starts.peek().is_some_and(|start| *start < end) {
            let mut updated = String::new();
            let mut last = 0;
            while let Some(start) = starts.next_if(|start| *start < end) {
                let at = start - offset;
                updated.push_str(&value[last..at]);
                updated.push_str("_xlfn.");
                last = at;
            }
            updated.push_str(&value[last..]);
            edits.push((range, escape_text(&updated).replace('\r', "&#13;")));
        }
        offset = end;
    }
}

fn cache_markup(prefix: &str, value: Value) -> Result<Option<(&'static str, String)>> {
    let markup = |kind, value: &str| formula_cache_value_markup(prefix, value, Some(kind));
    Ok(Some(match value {
        Value::Blank => return Ok(None),
        Value::Number(number) if number.is_finite() => ("n", markup("n", &number.to_string())),
        Value::Boolean(value) => ("b", markup("b", if value { "1" } else { "0" })),
        Value::Text(value) => ("str", markup("str", &value)),
        Value::Utf16Text(units) => ("str", super::text::utf16_cache_markup(prefix, &units)),
        Value::Error(CalculationError::Spill) => ("e", markup("e", "#VALUE!")),
        Value::Error(error) => {
            let token = error.to_string();
            validate_error_token(&token)?;
            ("e", markup("e", &token))
        }
        _ => bail!("unsupported stored formula result"),
    }))
}

fn spill_cache<'a, 'input>(
    cell: roxmltree::Node<'a, 'input>,
    known_error: bool,
    marker: Option<roxmltree::Node<'a, 'input>>,
) -> Result<Option<roxmltree::Node<'a, 'input>>> {
    let mut children = cell
        .children()
        .filter(|node| node.is_element() && Some(*node) != marker);
    let cache = children.next();
    ensure!(
        cell.attribute("cm").is_none()
            && (cell.attribute("vm").is_none() || known_error)
            && cache.is_none_or(|node| node.has_tag_name((MAIN_NS, "v")))
            && children.next().is_none(),
        "unsupported dynamic member cell layout"
    );
    Ok(cache)
}

fn place_calculated_cells(
    xml: &str,
    values: BTreeMap<Position, Value>,
    mut relocations: BTreeMap<u32, BTreeSet<u32>>,
    error_index: Option<usize>,
) -> Result<String> {
    let doc = Document::parse(xml)?;
    let data = doc
        .root_element()
        .children()
        .find(|node| node.has_tag_name((MAIN_NS, "sheetData")))
        .context("worksheet has no sheetData")?;
    let mut prefix = element_prefix(xml, data)?;
    if !prefix.is_empty() {
        prefix.push(':');
    }
    let mut pending = BTreeMap::<u32, BTreeMap<u32, String>>::new();
    for ((row, col), value) in values {
        let meta = if is_spill_error(&value) {
            format!(
                " vm=\"{}\"",
                error_index.context("spill member has no metadata index")?
            )
        } else {
            String::new()
        };
        let (kind, markup) = cache_markup(&prefix, value)?.context("empty new calculated cell")?;
        let cell = CellCoord { row, col }.reference();
        let kind = if kind == "n" {
            String::new()
        } else {
            format!(" t=\"{kind}\"")
        };
        pending.entry(row).or_default().insert(
            col,
            format!("<{prefix}c r=\"{cell}\"{kind}{meta}>{markup}</{prefix}c>"),
        );
    }
    let row_markup = |number, cells: BTreeMap<u32, String>| {
        format!(
            "<{prefix}row r=\"{number}\">{}</{prefix}row>",
            cells.into_values().collect::<String>()
        )
    };
    let mut insertions = BTreeMap::<usize, String>::new();
    let mut replacements = Vec::new();
    let mut previous = 0;
    for row in data
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "row")))
    {
        let number: u32 = row
            .attribute("r")
            .context("row has no coordinate")?
            .parse()?;
        ensure!(number > previous, "unordered worksheet rows");
        previous = number;
        let before = insertions.entry(row.range().start).or_default();
        while pending
            .first_key_value()
            .is_some_and(|(&next, _)| next < number)
        {
            let (number, cells) = pending.pop_first().expect("checked pending row");
            before.push_str(&row_markup(number, cells));
        }
        let mut moved = relocations.remove(&number).unwrap_or_default();
        let Some(mut cells) = pending
            .remove(&number)
            .or_else(|| (!moved.is_empty()).then(BTreeMap::new))
        else {
            continue;
        };
        let row_start = row.range().start;
        if xml[row_start..start_tag_end(xml, row_start)?].ends_with("/>") {
            ensure!(moved.is_empty(), "missing spill member in empty row");
            let range = row.range();
            let contents = cells.into_values().collect::<String>();
            let updated = replace_markup(
                &xml[range.clone()],
                &contents,
                &BTreeMap::new(),
                &BTreeSet::new(),
            )?;
            replacements.push((range, updated));
            continue;
        }
        let mut occupied = BTreeSet::new();
        let mut stationary = Vec::new();
        for cell in row
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "c")))
        {
            let coordinate =
                CellCoord::parse(cell.attribute("r").context("cell has no coordinate")?)?;
            ensure!(
                coordinate.row == number
                    && occupied.insert(coordinate.col)
                    && !cells.contains_key(&coordinate.col),
                "invalid or occupied spill cell"
            );
            let range = cell.range();
            if moved.remove(&coordinate.col) {
                cells.insert(coordinate.col, xml[range.clone()].to_owned());
                replacements.push((range, String::new()));
            } else {
                stationary.push((coordinate.col, range.start));
            }
        }
        ensure!(moved.is_empty(), "missing spill member for relocation");
        // Insert before the first greater physical column, preserving the
        // relative order of all unaffected records even in a descending row.
        for (column, start) in stationary {
            let before = insertions.entry(start).or_default();
            while cells
                .first_key_value()
                .is_some_and(|(&col, _)| col < column)
            {
                before.push_str(&cells.pop_first().expect("checked pending cell").1);
            }
        }
        let end = row
            .children()
            .find(|node| node.is_element() && !node.has_tag_name((MAIN_NS, "c")))
            .map_or_else(
                || closing_tag_start(xml, row).map(|end| row.range().start + end),
                |node| Ok(node.range().start),
            )?;
        insertions
            .entry(end)
            .or_default()
            .extend(cells.into_values());
    }
    let end = data.range().start + closing_tag_start(xml, data)?;
    ensure!(
        relocations.is_empty(),
        "missing row for spill member relocation"
    );
    let after = insertions.entry(end).or_default();
    for (number, cells) in pending {
        after.push_str(&row_markup(number, cells));
    }
    replacements.extend(
        insertions
            .into_iter()
            .filter(|(_, markup)| !markup.is_empty())
            .map(|(at, markup)| (at..at, markup)),
    );
    replacements.sort_unstable_by_key(|(range, _)| (range.start, range.end));
    let mut updated = xml.to_owned();
    for (range, markup) in replacements.into_iter().rev() {
        updated.replace_range(range, &markup);
    }
    Ok(updated)
}

fn publish(snapshot: &[u8], parts: rich_error::PackageEdits, output: &Path) -> Result<()> {
    crate::xlsx_publish::publish_new(output, |file| rewrite_archive(snapshot, file, parts))
}

pub(super) fn rewrite_archive<W: Write + Seek>(
    snapshot: &[u8],
    mut output: W,
    mut parts: rich_error::PackageEdits,
) -> Result<W> {
    if parts.replace.is_empty() && parts.add.is_empty() && parts.remove_chain.is_none() {
        output.write_all(snapshot)?;
        return Ok(output);
    }
    let mut source = ZipArchive::new(Cursor::new(snapshot))?;
    let mut destination = ZipWriter::new(output);
    destination.set_raw_comment(source.comment().into());
    for index in 0..source.len() {
        let entry = source.by_index_raw(index)?;
        if parts.remove_chain.as_deref() == Some(entry.name()) {
            parts.remove_chain = None;
        } else if let Some(xml) = parts.replace.remove(entry.name()) {
            destination.start_file(entry.name(), entry.options())?;
            destination.write_all(xml.as_bytes())?;
        } else {
            destination.raw_copy_file(entry)?;
        }
    }
    ensure!(
        parts.replace.is_empty() && parts.remove_chain.is_none(),
        "modified part missing from input ZIP"
    );
    for (name, xml) in parts.add {
        destination.start_file(
            name,
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated),
        )?;
        destination.write_all(xml.as_bytes())?;
    }
    Ok(destination.finish()?)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn saved_formulatext_prefixes_preserve_quoted_text_in_xml() {
        let parts = [
            r#"<f>FORMULATEXT(D1)&amp;&quot;FORMULATEXT(D2)&quot;</f>"#,
            r#"<f><![CDATA[FORMULATEXT(D1)&"FORMULATEXT(D2)"]]></f>"#,
        ];
        for xml in parts {
            let doc = Document::parse(xml).unwrap();
            let mut edits = Vec::new();
            add_formulatext_prefixes(xml, doc.root_element(), &mut edits);
            let saved = crate::apply_xml_edits(xml, edits);
            let doc = Document::parse(&saved).unwrap();
            assert_eq!(
                formula_content(doc.root_element()),
                r#"_xlfn.FORMULATEXT(D1)&"FORMULATEXT(D2)""#
            );
        }
    }

    #[test]
    fn places_current_spill_members_before_a_larger_physical_column() {
        let xml = format!(
            r#"<worksheet xmlns="{MAIN_NS}"><sheetData><row r="5" s="2">
                <c r="C5" cm="1"><f t="array" ref="C5:D5">_xlfn.SEQUENCE(1,3)</f><v>1</v></c>
                <c r="AA5"><v>99</v></c><c r="D5" s="3"><v>2</v></c><c r="B5"><v>87</v></c>
                </row></sheetData></worksheet>"#
        );
        let values = BTreeMap::from([
            ((5, 3), Value::Number(11.0)),
            ((5, 4), Value::Number(12.0)),
            ((5, 5), Value::Number(13.0)),
        ]);
        let spill = SpillCells {
            current: BTreeMap::from([((5, 3), true), ((5, 4), false), ((5, 5), false)]),
            original: BTreeSet::from([(5, 3), (5, 4)]),
            skipped: BTreeSet::from([(5, 2), (5, 4)]),
            ..SpillCells::default()
        };
        let updated =
            update_caches(&xml, values, &spill, &BTreeSet::new(), &BTreeMap::new()).unwrap();
        let doc = Document::parse(&updated).unwrap();
        let positions: Vec<_> = doc
            .descendants()
            .filter(|node| node.has_tag_name((MAIN_NS, "c")))
            .filter_map(|node| node.attribute("r"))
            .collect();
        assert_eq!(positions, ["C5", "D5", "E5", "AA5", "B5"]);
        assert!(updated.contains(r#"<c r="D5" s="3"><v>12</v></c>"#));
        assert!(updated.contains(r#"<c r="AA5"><v>99</v></c><c r="B5"><v>87</v></c>"#));
    }

    #[test]
    fn updates_existing_and_missing_caches_in_the_cell_namespace() {
        let xml = format!(
            r#"<x:worksheet xmlns:x="{MAIN_NS}">
<x:sheetData><x:row r="1"><x:c r="A1" t="n" s="2"><x:f>1&lt;2</x:f></x:c><x:c r="B1"><x:f>"yes"</x:f><x:v>99</x:v></x:c></x:row></x:sheetData>
</x:worksheet>"#
        );
        let values = BTreeMap::from([
            ((1, 1), Value::Boolean(true)),
            ((1, 2), Value::Text(" _x0041_ ".to_owned())),
        ]);
        let updated = update_caches(
            &xml,
            values,
            &SpillCells::default(),
            &BTreeSet::new(),
            &BTreeMap::new(),
        )
        .unwrap();
        assert!(updated.contains(r#"<x:c r="A1" t="b" s="2"><x:f>1&lt;2</x:f><x:v>1</x:v></x:c>"#));
        assert!(updated.contains(
            r#"<x:c r="B1" t="str"><x:f>"yes"</x:f><x:v xml:space="preserve"> _x005F_x0041_ </x:v></x:c>"#
        ));
        let document = Document::parse(&updated).unwrap();
        assert_eq!(
            document
                .descendants()
                .filter(|node| node.has_tag_name((MAIN_NS, "v")))
                .count(),
            2
        );
    }

    #[test]
    fn writes_fixed_caches_without_changing_the_displaced_declaration() {
        let anchor = r#"<p:f t='array' ref='C5:C7' ca='1'>ROW(C5:C7)</p:f>"#;
        let sibling = r#"<p:c r='D6' s='9'><p:v>77</p:v></p:c>"#;
        let xml = format!(
            r#"<p:worksheet xmlns:p="{MAIN_NS}"><p:dimension ref='C2:D6'/><p:sheetData>
                <p:row r='2'><p:c r='C2' s='2'>{anchor}<p:v>99</p:v></p:c></p:row>
                <p:row r='3'><p:c r='C3' s='3'><p:v>99</p:v></p:c></p:row>
                <p:row r='5' s='5'/>
                <p:row r='6'><p:c r='C6' s='6'><p:v>99</p:v></p:c>{sibling}</p:row>
                </p:sheetData></p:worksheet>"#
        );
        let mut values = BTreeMap::from([
            ((2, 3), Value::Number(5.0)),
            ((3, 3), Value::Boolean(true)),
            ((4, 3), Value::Text(" plain & typed ".to_owned())),
        ]);
        values.extend((5..=7).map(|row| ((row, 3), Value::Error(CalculationError::NA))));
        let fixed = (2..=7).map(|row| ((row, 3), row == 2)).collect();
        let updated = update_caches(
            &xml,
            values,
            &SpillCells::default(),
            &BTreeSet::new(),
            &fixed,
        )
        .unwrap();
        assert!(updated.contains(anchor));
        assert!(updated.contains(sibling));
        assert!(updated.contains(r#"<p:dimension ref='C2:D7'/>"#));
        assert!(updated.contains(r#"<p:c r='C3' s='3' t="b"><p:v>1</p:v></p:c>"#));
        assert!(updated.contains(
            r#"<p:c r="C4" t="str"><p:v xml:space="preserve"> plain &amp; typed </p:v></p:c>"#
        ));
        assert!(updated
            .contains(r#"<p:row r='5' s='5'><p:c r="C5" t="e"><p:v>#N/A</p:v></p:c></p:row>"#));
        assert!(updated.contains(r#"<p:c r='C6' s='6' t="e"><p:v>#N/A</p:v></p:c>"#));
        assert!(updated.contains(r#"<p:row r="7"><p:c r="C7" t="e"><p:v>#N/A</p:v></p:c></p:row>"#));
        let doc = Document::parse(&updated).unwrap();
        assert_eq!(
            doc.descendants()
                .filter(|node| node.has_tag_name((MAIN_NS, "f")))
                .count(),
            1
        );
        assert!(!updated.contains(" cm="));
        assert!(!updated.contains(" vm="));
    }
}
