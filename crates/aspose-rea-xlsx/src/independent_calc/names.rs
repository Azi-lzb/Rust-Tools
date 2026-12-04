use crate::MAIN_NS;
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use std::{collections::BTreeMap, sync::Arc};

#[derive(Default)]
pub(super) struct Names {
    by_scope: BTreeMap<Option<usize>, BTreeMap<String, Name>>,
}

#[derive(Clone)]
pub(super) struct Name {
    pub(super) index: usize,
    pub(super) scope: Option<usize>,
    pub(super) definition: Arc<str>,
}

impl Names {
    pub(super) fn read(doc: &Document<'_>, sheet_count: usize) -> Result<Self> {
        let mut names = Self::default();
        let Some(group) = doc
            .root_element()
            .children()
            .find(|node| node.has_tag_name((MAIN_NS, "definedNames")))
        else {
            return Ok(names);
        };
        for (index, node) in group
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "definedName")))
            .enumerate()
        {
            let label = node.attribute("name").context("defined name has no name")?;
            let scope = node
                .attribute("localSheetId")
                .map(str::parse::<usize>)
                .transpose()
                .with_context(|| format!("invalid localSheetId for defined name {label:?}"))?;
            ensure!(
                scope.is_none_or(|index| index < sheet_count),
                "localSheetId for defined name {label:?} is outside the worksheet list"
            );
            let definition = node.text().unwrap_or_default().into();
            let existing = names.by_scope.entry(scope).or_default().insert(
                label.to_uppercase(),
                Name {
                    index,
                    scope,
                    definition,
                },
            );
            ensure!(
                existing.is_none(),
                "duplicate defined name {label:?} in the same scope"
            );
        }
        Ok(names)
    }

    pub(super) fn resolve(&self, local_sheet: usize, label: &str) -> Option<Name> {
        let normalized = label.to_uppercase();
        [Some(local_sheet), None]
            .into_iter()
            .find_map(|scope| self.by_scope.get(&scope)?.get(&normalized).cloned())
    }
}
