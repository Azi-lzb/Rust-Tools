use crate::{
    biff_records::SheetPrintLayout,
    part_text, sheet_order, upsert_root_child,
    xls_comment_conversion::{append, content_type, relation},
    XlsxEditor, MAIN_NS, OFFICE_REL_NS,
};
use anyhow::{ensure, Result};
use std::collections::BTreeMap;

const CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings";
const CONTENT_NS: &str = "http://schemas.openxmlformats.org/package/2006/content-types";

pub(crate) fn write(editor: &mut XlsxEditor, layouts: &[(&str, &SheetPrintLayout)]) -> Result<()> {
    let mut settings = layouts
        .iter()
        .filter_map(|(name, layout)| {
            layout
                .printer_settings
                .as_deref()
                .map(|bytes| (*name, bytes))
        })
        .peekable();
    if settings.peek().is_none() {
        return Ok(());
    }

    let types = part_text(&editor.parts, "[Content_Types].xml")?;
    let doc = roxmltree::Document::parse(&types)?;
    let bin_default = doc.root_element().children().find(|node| {
        node.has_tag_name((CONTENT_NS, "Default"))
            && node
                .attribute("Extension")
                .is_some_and(|extension| extension.eq_ignore_ascii_case("bin"))
    });
    if bin_default.is_none() {
        content_type(editor, "Default", "Extension", "bin", CONTENT_TYPE)?;
    }
    let needs_override =
        bin_default.is_some_and(|node| node.attribute("ContentType") != Some(CONTENT_TYPE));

    for (index, (sheet, bytes)) in settings.enumerate() {
        let owner = editor.sheet(sheet)?.part.clone();
        let xml = part_text(&editor.parts, &owner)?;
        let doc = roxmltree::Document::parse(&xml)?;
        let mut setups = doc
            .root_element()
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "pageSetup")));
        let setup = setups.next();
        ensure!(
            setups.next().is_none()
                && setup.is_none_or(|node| node.attribute((OFFICE_REL_NS, "id")).is_none()),
            "generated sheet {sheet:?} already has conflicting pageSetup bindings"
        );

        let file = format!("printerSettings{}.bin", index + 1);
        let part = format!("xl/printerSettings/{file}");
        let id = relation(
            editor,
            &owner,
            "printerSettings",
            &format!("../printerSettings/{file}"),
        )?;
        let mut attrs = BTreeMap::from([
            ("xmlns:r".to_owned(), OFFICE_REL_NS.to_owned()),
            ("r:id".to_owned(), id),
        ]);
        // A valid Pls can coexist with fNoPls; the reference still writes a
        // relationship and a portrait pageSetup when no other attribute applies.
        if setup.is_none() {
            attrs.insert("orientation".to_owned(), "portrait".to_owned());
        }
        let xml = upsert_root_child(
            &xml,
            "pageSetup",
            &attrs,
            &Default::default(),
            "",
            sheet_order(),
        )?;
        editor.set_part_text(&owner, &xml)?;
        append(editor, &part, bytes.to_vec())?;
        if needs_override {
            content_type(
                editor,
                "Override",
                "PartName",
                &format!("/{part}"),
                CONTENT_TYPE,
            )?;
        }
    }
    Ok(())
}
