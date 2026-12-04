use crate::{element_inner, element_prefix, insert_child_ordered, replace_node, MAIN_NS};
use anyhow::{ensure, Result};
use roxmltree::{Document, Node};
use std::collections::{BTreeMap, BTreeSet};

pub(crate) struct Formats<'a> {
    doc: Document<'a>,
    remaining: String,
    original_count: usize,
    new: BTreeMap<String, usize>,
}

impl<'a> Formats<'a> {
    pub(crate) fn new(original: &'a str) -> Result<Self> {
        let doc = Document::parse(original)?;
        let root = doc.root_element();
        ensure!(
            root.has_tag_name((MAIN_NS, "styleSheet")),
            "unexpected conditional stylesheet namespace"
        );
        let tables = root
            .children()
            .filter(|n| n.has_tag_name((MAIN_NS, "dxfs")))
            .collect::<Vec<_>>();
        ensure!(tables.len() <= 1, "duplicate conditional style table");
        let mut original_count = 0;
        if let Some(table) = tables.first() {
            original_count = table.children().filter(|n| n.is_element()).count();
            ensure!(
                table
                    .children()
                    .filter(|n| n.is_element())
                    .all(|n| n.has_tag_name((MAIN_NS, "dxf"))),
                "unknown differential style child"
            );
        }
        Ok(Self {
            doc,
            remaining: String::new(),
            original_count,
            new: BTreeMap::new(),
        })
    }

    pub(crate) fn id(&mut self, xml: &str) -> usize {
        if let Some(&id) = self.new.get(xml) {
            return id;
        }
        let id = self.original_count + self.new.len();
        self.new.insert(xml.to_owned(), id);
        self.remaining.push_str(xml);
        id
    }

    pub(crate) fn finish(self, original: &str) -> Result<String> {
        let count = self.original_count + self.new.len();
        if let Some(table) = self
            .doc
            .root_element()
            .children()
            .find(|n| n.has_tag_name((MAIN_NS, "dxfs")))
        {
            let inner = format!("{}{}", element_inner(original, table)?, self.remaining);
            replace_node(
                original,
                table,
                &inner,
                &BTreeMap::from([("count".into(), count.to_string())]),
                &BTreeSet::new(),
            )
        } else {
            let prefix = self.root_prefix(original)?;
            let xml = format!(
                "<{prefix}dxfs count=\"{count}\">{}</{prefix}dxfs>",
                self.remaining
            );
            insert_child_ordered(
                original,
                "styleSheet",
                &xml,
                None,
                &[
                    "numFmts",
                    "fonts",
                    "fills",
                    "borders",
                    "cellStyleXfs",
                    "cellXfs",
                    "cellStyles",
                    "dxfs",
                    "tableStyles",
                    "colors",
                    "extLst",
                ],
            )
        }
    }

    pub(crate) fn root_prefix(&self, original: &str) -> Result<String> {
        qualified_prefix(original, self.doc.root_element())
    }

    pub(crate) fn entry_prefix(&self, original: &str) -> Result<String> {
        let root = self.doc.root_element();
        let parent = root
            .children()
            .find(|node| node.has_tag_name((MAIN_NS, "dxfs")));
        qualified_prefix(original, parent.unwrap_or(root))
    }

    pub(crate) fn existing(&self) -> impl Iterator<Item = Node<'_, 'a>> {
        self.doc
            .root_element()
            .children()
            .find(|node| node.has_tag_name((MAIN_NS, "dxfs")))
            .into_iter()
            .flat_map(|table| table.children())
            .filter(|node| node.has_tag_name((MAIN_NS, "dxf")))
    }
}

pub(crate) fn qualified_prefix(original: &str, node: Node<'_, '_>) -> Result<String> {
    let mut prefix = element_prefix(original, node)?;
    if !prefix.is_empty() {
        prefix.push(':');
    }
    Ok(prefix)
}
