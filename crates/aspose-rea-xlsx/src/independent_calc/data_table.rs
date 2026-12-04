use super::{
    dynamic, Address, Calculation, CellCoord, Position, Sheet, Value, MAX_DEPTH, MAX_VISITS,
};
use crate::parse_cell_range;
use anyhow::{ensure, Context, Result};
use roxmltree::Node;
use std::{collections::BTreeMap, sync::Arc};

#[derive(Clone, Copy)]
enum Inputs {
    Row(Position),
    Column(Position),
    RowAndColumn { row: Position, column: Position },
}

struct Scenario {
    formula: Address,
    first: (Position, Address),
    second: Option<(Position, Address)>,
}

#[derive(Default)]
pub(super) struct Tables {
    definitions: BTreeMap<Address, Inputs>,
    pub(super) members: BTreeMap<Address, Address>,
}

impl Tables {
    fn scenario(&self, anchor: Address, (sheet, (row, col)): Address) -> Scenario {
        let (first_row, first_col) = anchor.1;
        let horizontal = (sheet, (first_row - 1, col));
        let vertical = (sheet, (row, first_col - 1));
        match self.definitions[&anchor] {
            Inputs::Row(input) => Scenario {
                formula: vertical,
                first: (input, horizontal),
                second: None,
            },
            Inputs::Column(input) => Scenario {
                formula: horizontal,
                first: (input, vertical),
                second: None,
            },
            Inputs::RowAndColumn { row, column } => Scenario {
                formula: (sheet, (first_row - 1, first_col - 1)),
                first: (row, horizontal),
                second: Some((column, vertical)),
            },
        }
    }

    pub(super) fn references(
        &self,
        anchor: Address,
        address: Address,
    ) -> impl Iterator<Item = Address> {
        let scenario = self.scenario(anchor, address);
        [scenario.formula, scenario.first.1]
            .into_iter()
            .chain(scenario.second.map(|(_, header)| header))
    }

    pub(super) fn record(
        &mut self,
        sheet: usize,
        anchor: Position,
        formula: Node<'_, '_>,
    ) -> Result<bool> {
        if flag(formula, "del1")? || flag(formula, "del2")? {
            return Ok(false);
        }
        let (first, last) = parse_cell_range(
            formula
                .attribute("ref")
                .context("data table has no result range")?,
        )?;
        ensure!(
            (first.row, first.col) == anchor && first.row > 1 && first.col > 1,
            "data table anchor or headers are outside its expected worksheet layout"
        );
        let input = |attr| -> Result<Position> {
            let reference = formula
                .attribute(attr)
                .context("data table has no input cell")?;
            let coordinate = CellCoord::parse(reference)?;
            Ok((coordinate.row, coordinate.col))
        };
        let first_input = input("r1")?;
        let inputs = if flag(formula, "dt2D")? {
            let second_input = input("r2")?;
            ensure!(
                first_input != second_input,
                "two-variable data table must have distinct input cells"
            );
            Inputs::RowAndColumn {
                row: first_input,
                column: second_input,
            }
        } else if flag(formula, "dtr")? {
            Inputs::Row(first_input)
        } else {
            Inputs::Column(first_input)
        };
        let size = u64::from(last.row - first.row + 1) * u64::from(last.col - first.col + 1);
        ensure!(
            size <= (MAX_VISITS - self.members.len()) as u64,
            "data table result ranges exceed calculation budget"
        );
        let owner = (sheet, anchor);
        self.definitions.insert(owner, inputs);
        for row in first.row..=last.row {
            for col in first.col..=last.col {
                ensure!(
                    self.members.insert((sheet, (row, col)), owner).is_none(),
                    "overlapping data table result ranges"
                );
            }
        }
        Ok(true)
    }

    pub(super) fn verify_sheet(
        &self,
        index: usize,
        sheet: &Sheet,
        arrays: &dynamic::Arrays,
    ) -> Result<()> {
        for (&address, _) in self
            .members
            .range((index, (1, 1))..=(index, (1_048_576, 16_384)))
        {
            ensure!(
                !sheet.formulas.contains_key(&address.1)
                    && !sheet.is_grouped(address.1)
                    && !arrays.members.contains_key(&address)
                    && !arrays.legacy.members.contains_key(&address),
                "data table result overlaps another formula on worksheet {:?}",
                sheet.name
            );
        }
        Ok(())
    }
}

fn flag(node: Node<'_, '_>, name: &str) -> Result<bool> {
    match node.attribute(name) {
        None | Some("0" | "false") => Ok(false),
        Some("1" | "true") => Ok(true),
        Some(value) => anyhow::bail!("invalid data table {name}={value:?}"),
    }
}

impl Calculation {
    pub(super) fn evaluate_data_table(
        &mut self,
        anchor: Address,
        address: Address,
        depth: usize,
    ) -> Result<Value> {
        ensure!(
            !self.active_tables.contains(&anchor),
            "circular data table dependency"
        );
        ensure!(
            self.active_tables.len() < MAX_DEPTH,
            "nested data table calculation exceeds depth limit"
        );
        let Scenario {
            formula,
            first,
            second,
        } = self.tables.scenario(anchor, address);
        let mut overrides = self.scenario_inputs.clone();
        for (input, header) in std::iter::once(first).chain(second) {
            overrides.insert((address.0, input), self.cell(header, depth)?);
        }

        // A scenario must not reuse, overwrite, or invalidate the workbook's
        // normal memo. Share the read-only model and start a fresh evaluation.
        let mut scenario = Self::from_sheets(Arc::clone(&self.sheets));
        scenario.cell_order = self.cell_order.clone();
        scenario.names = Arc::clone(&self.names);
        scenario.date_system = self.date_system;
        scenario.inputs = self.inputs.clone();
        scenario.scenario_inputs = overrides;
        scenario.visits_left = self.visits_left;
        scenario.dynamic = self.dynamic.for_scenario();
        scenario.structured_tables = Arc::clone(&self.structured_tables);
        scenario.tables = Arc::clone(&self.tables);
        scenario.active_tables = self.active_tables.clone();
        scenario.active_tables.insert(anchor);

        let result = scenario.cell(formula, depth);
        self.visits_left = scenario.visits_left;
        let value = result?;
        let frame = self.reads.last_mut().expect("data table evaluation frame");
        frame.dependencies.insert(formula);
        frame
            .dependencies
            .extend(scenario.dependencies.into_values().flatten());
        frame
            .ranges
            .extend(scenario.range_reads.into_values().flatten());
        frame.volatile_dependency = !scenario.volatile.is_empty();
        Ok(value)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::independent_calc::{read_formulas_with_groups, CellOrder, NumericEdit, MAIN_NS};
    use calamine::Data;
    use std::collections::BTreeSet;

    #[test]
    fn data_table_overrides_are_isolated_and_cross_sheet_edits_reach_results() {
        let xml = format!(
            r#"<worksheet xmlns="{MAIN_NS}"><sheetData>
              <row r="1"><c r="B1"><f>Inputs!A1+1</f></c><c r="B2"><f>SUM(E9:E10)</f></c></row>
              <row r="8"><c r="E8"><f>100*B1+Inputs!A1</f></c></row>
              <row r="9"><c r="E9"><f t="dataTable" ref="E9:E10" r1="B1"/></c></row>
            </sheetData></worksheet>"#
        );
        let mut tables = Tables::default();
        let data = read_formulas_with_groups(
            "Sensitivity",
            &xml,
            BTreeMap::from([((9, 4), Data::Int(2)), ((10, 4), Data::Int(4))]),
            &mut dynamic::Arrays::default(),
            0,
            &BTreeSet::new(),
            Some((&mut CellOrder::default(), &mut tables)),
        )
        .unwrap();
        let inputs = Sheet {
            name: "Inputs".into(),
            values: BTreeMap::from([((1, 1), Data::Int(3))]),
            formulas: BTreeMap::new(),
            excluded: Vec::new(),
        };
        let mut calc = Calculation::from_sheets(vec![data, inputs]);
        calc.tables = Arc::new(tables);
        assert_eq!(calc.cell((0, (2, 2)), 0).unwrap(), Value::Number(606.0));
        assert_eq!(calc.cell((0, (1, 2)), 0).unwrap(), Value::Number(4.0));

        let invalidated = calc
            .edit(&NumericEdit {
                sheet: "Inputs".into(),
                cell: "A1".into(),
                number: 7.0,
            })
            .unwrap();
        assert!(invalidated.contains(&("Sensitivity".into(), "B2".into())));
        assert_eq!(calc.cell((0, (9, 5)), 0).unwrap(), Value::Number(207.0));
        assert_eq!(calc.cell((0, (10, 5)), 0).unwrap(), Value::Number(407.0));
        assert_eq!(calc.cell((0, (2, 2)), 0).unwrap(), Value::Number(614.0));
        assert_eq!(calc.cell((0, (1, 2)), 0).unwrap(), Value::Number(8.0));
    }
}
