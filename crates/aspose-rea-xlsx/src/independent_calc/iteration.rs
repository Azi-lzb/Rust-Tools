use super::{read_value, Address, Calculation, Value, MAIN_NS, MAX_VISITS};
use anyhow::{ensure, Context, Result};
use roxmltree::Document;
use std::collections::{BTreeMap, BTreeSet};

#[derive(Clone, Copy)]
pub(super) struct Settings {
    max_rounds: u32,
    max_change: f64,
}

impl Settings {
    pub(super) fn read(workbook: &Document<'_>) -> Result<Option<Self>> {
        let Some(node) = workbook
            .root_element()
            .children()
            .find(|node| node.has_tag_name((MAIN_NS, "calcPr")))
        else {
            return Ok(None);
        };
        if !matches!(node.attribute("iterate"), Some("1" | "true")) {
            return Ok(None);
        }
        let max_rounds = node
            .attribute("iterateCount")
            .unwrap_or("100")
            .parse::<u32>()
            .context("invalid workbook iterateCount")?;
        let max_change = node
            .attribute("iterateDelta")
            .unwrap_or("0.001")
            .parse::<f64>()
            .context("invalid workbook iterateDelta")?;
        ensure!(
            max_change.is_finite() && max_change >= 0.0,
            "invalid workbook iterateDelta"
        );
        Ok(Some(Self {
            max_rounds,
            max_change,
        }))
    }

    fn stable(self, before: &Value, after: &Value) -> bool {
        match (before, after) {
            (Value::Number(before), Value::Number(after)) => {
                (before - after).abs() <= self.max_change
            }
            _ => before == after,
        }
    }
}

#[derive(Debug)]
pub(super) struct WaitForIteration;

impl std::fmt::Display for WaitForIteration {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str("resolve circular dependency by iteration")
    }
}

impl std::error::Error for WaitForIteration {}

type Reads = BTreeMap<Address, BTreeSet<Address>>;

struct Discovery {
    pending: BTreeSet<Address>,
    interrupted_reads: Option<Reads>,
}

enum Pass {
    Discover(Discovery),
    Sweep(BTreeMap<Address, Value>),
}

pub(super) struct Iteration {
    settings: Settings,
    pass: Option<Pass>,
    last_participants: BTreeSet<Address>,
    prior_results: BTreeMap<Address, Value>,
    dirty: bool,
}

impl Iteration {
    pub(super) fn new(settings: Settings) -> Self {
        Self {
            settings,
            pass: None,
            last_participants: BTreeSet::new(),
            prior_results: BTreeMap::new(),
            dirty: true,
        }
    }

    pub(super) fn edit(&mut self, memo: &BTreeMap<Address, Value>) -> &BTreeSet<Address> {
        self.dirty = true;
        self.prior_results.clone_from(memo);
        &self.last_participants
    }

    pub(super) fn discover(&self) -> bool {
        matches!(self.pass, Some(Pass::Discover(_)))
    }

    pub(super) fn resolve(&self, address: Address) -> Result<Option<Value>> {
        match &self.pass {
            Some(Pass::Discover(discovery)) if discovery.pending.contains(&address) => {
                Err(WaitForIteration.into())
            }
            Some(Pass::Sweep(values)) => Ok(values.get(&address).cloned()),
            _ => Ok(None),
        }
    }

    pub(super) fn defer(&mut self, addresses: impl IntoIterator<Item = Address>) {
        if let Some(Pass::Discover(discovery)) = &mut self.pass {
            discovery.pending.extend(addresses);
        }
    }

    pub(super) fn record_interrupted(&mut self, address: Address, reads: &BTreeSet<Address>) {
        if let Some(Pass::Discover(discovery)) = &mut self.pass {
            if let Some(graph) = &mut discovery.interrupted_reads {
                graph.insert(address, reads.clone());
            }
        }
    }
}

impl Calculation {
    pub(super) fn settle_iterations(&mut self) -> Result<()> {
        let Some(iteration) = self.iteration.as_mut().filter(|state| state.dirty) else {
            return Ok(());
        };
        let settings = iteration.settings;
        iteration.pass = Some(Pass::Discover(Discovery {
            pending: BTreeSet::new(),
            interrupted_reads: (settings.max_rounds == 0).then(BTreeMap::new),
        }));
        self.visits_left = MAX_VISITS;
        let result = self.run_iterations(settings);
        let iteration = self
            .iteration
            .as_mut()
            .expect("active iterative calculation");
        iteration.pass = None;
        iteration.prior_results.clear();
        match result {
            Ok(participants) => {
                iteration.last_participants = participants;
                iteration.dirty = false;
                Ok(())
            }
            Err(error) => Err(error),
        }
    }

    fn run_iterations(&mut self, settings: Settings) -> Result<BTreeSet<Address>> {
        let formulas: Vec<_> = self
            .sheets
            .iter()
            .enumerate()
            .flat_map(|(sheet, data)| data.formulas.keys().map(move |&position| (sheet, position)))
            .collect();
        for address in formulas {
            if let Err(error) = self.cell(address, 0) {
                if error.downcast_ref::<WaitForIteration>().is_none() {
                    return Err(error);
                }
            }
        }
        let iteration = self
            .iteration
            .as_mut()
            .expect("active iterative calculation");
        let Some(Pass::Discover(Discovery {
            pending,
            interrupted_reads,
        })) = iteration.pass.take()
        else {
            unreachable!("iterative discovery pass");
        };
        if pending.is_empty() {
            return Ok(pending);
        }
        let mut seeds = BTreeMap::new();
        for &(sheet, position) in &pending {
            let address = (sheet, position);
            let value = match iteration.prior_results.get(&address) {
                Some(value) => value.clone(),
                None => read_value(self.sheets[sheet].values.get(&position))?,
            };
            seeds.insert(address, value);
        }
        if let Some(mut graph) = interrupted_reads {
            let circular = circular_members(&pending, &graph);
            for (address, value) in seeds {
                let value = if value == Value::Blank && circular.contains(&address) {
                    Value::Number(0.0)
                } else {
                    value
                };
                self.memo.insert(address, value);
                self.save_reads(address, graph.remove(&address).unwrap_or_default());
            }
            return Ok(pending);
        }
        for value in seeds.values_mut() {
            if *value == Value::Blank {
                *value = Value::Number(0.0);
            }
        }
        iteration.pass = Some(Pass::Sweep(seeds));
        // An earlier formula in the sweep can supply its updated value to later formulas.
        // Cells later in the sweep supply their previous values until their turn.
        for _ in 0..settings.max_rounds {
            let mut stable = true;
            for &address in &pending {
                let value = self.evaluate_formula(address, 0)?;
                let iteration = self
                    .iteration
                    .as_mut()
                    .expect("active iterative calculation");
                let Some(Pass::Sweep(values)) = &mut iteration.pass else {
                    unreachable!("iterative value pass");
                };
                let previous = values.get_mut(&address).expect("seeded iterative formula");
                stable &= settings.stable(previous, &value);
                *previous = value;
            }
            if stable {
                break;
            }
        }
        Ok(pending)
    }
}

// Compute strongly connected components with two iterative traversals.
// A dependent of a circular component retains its own optional seed.
fn circular_members(pending: &BTreeSet<Address>, reads: &Reads) -> BTreeSet<Address> {
    let mut reverse: BTreeMap<Address, Vec<Address>> = BTreeMap::new();
    for &address in pending {
        for dependency in reads.get(&address).into_iter().flatten() {
            if pending.contains(dependency) {
                reverse.entry(*dependency).or_default().push(address);
            }
        }
    }
    let mut visited = BTreeSet::new();
    let mut finished = Vec::new();
    for &start in pending {
        let mut stack = vec![(start, false)];
        while let Some((node, done)) = stack.pop() {
            if done {
                finished.push(node);
            } else if visited.insert(node) {
                stack.push((node, true));
                for &dependency in reads.get(&node).into_iter().flatten() {
                    if pending.contains(&dependency) && !visited.contains(&dependency) {
                        stack.push((dependency, false));
                    }
                }
            }
        }
    }

    visited.clear();
    let mut circular = BTreeSet::new();
    for start in finished.into_iter().rev() {
        let mut component = Vec::new();
        let mut stack = vec![start];
        while let Some(node) = stack.pop() {
            if visited.insert(node) {
                component.push(node);
                stack.extend(reverse.get(&node).into_iter().flatten().copied());
            }
        }
        if component.len() > 1
            || component
                .first()
                .is_some_and(|node| reads.get(node).is_some_and(|edges| edges.contains(node)))
        {
            circular.extend(component);
        }
    }
    circular
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::independent_calc::{Formula, NumericEdit, Sheet};
    use calamine::Data;

    #[test]
    fn zero_rounds_only_default_missing_cycle_member_values_to_zero() {
        let mut formulas = BTreeMap::new();
        for row in 1..220 {
            formulas.insert((row, 1), Formula::ordinary(format!("A{}+1", row + 1)));
        }
        formulas.insert((220, 1), Formula::ordinary("A1+1".into()));
        formulas.insert((221, 1), Formula::ordinary("A220+1".into()));
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Results".into(),
            values: BTreeMap::from([((100, 1), Data::Int(-9))]),
            formulas,
            excluded: Vec::new(),
        }]);
        calc.iteration = Some(Iteration::new(Settings {
            max_rounds: 0,
            max_change: 0.001,
        }));
        let controls = ["A1".into(), "A100".into(), "A220".into(), "A221".into()];
        let values: Vec<_> = calc
            .preview("Results", &controls)
            .unwrap()
            .into_iter()
            .map(|cell| cell.calculated)
            .collect();
        assert_eq!(
            values,
            [
                Value::Number(0.0),
                Value::Number(-9.0),
                Value::Number(0.0),
                Value::Blank
            ]
        );
    }

    #[test]
    fn later_iterations_start_from_the_latest_explicit_result() {
        let mut calc = Calculation::from_sheets(vec![Sheet {
            name: "Results".into(),
            values: BTreeMap::from([((1, 3), Data::Int(0))]),
            formulas: BTreeMap::from([
                ((1, 1), Formula::ordinary("IF(C1,A2,10)".into())),
                ((2, 1), Formula::ordinary("(A1+20)/2".into())),
                ((3, 1), Formula::ordinary("IFERROR(A1,100)".into())),
            ]),
            excluded: Vec::new(),
        }]);
        calc.iteration = Some(Iteration::new(Settings {
            max_rounds: 2,
            max_change: 0.0001,
        }));
        let controls = ["A1".into(), "A2".into(), "A3".into()];
        let values = |calc: &mut Calculation| {
            calc.preview("Results", &controls)
                .unwrap()
                .into_iter()
                .map(|cell| cell.calculated)
                .collect::<Vec<_>>()
        };
        let edit = |calc: &mut Calculation, cell: &str, number| {
            calc.edit(&NumericEdit {
                sheet: "Results".into(),
                cell: cell.into(),
                number,
            })
            .unwrap()
        };
        let dormant = [
            Value::Number(10.0),
            Value::Number(15.0),
            Value::Number(10.0),
        ];
        let active = [
            Value::Number(17.5),
            Value::Number(18.75),
            Value::Number(17.5),
        ];
        assert_eq!(values(&mut calc), dormant);
        edit(&mut calc, "C1", 1.0);
        assert_eq!(values(&mut calc), active);
        assert_eq!(edit(&mut calc, "C2", 8.0).len(), 3);
        assert_eq!(
            values(&mut calc),
            [
                Value::Number(19.375),
                Value::Number(19.6875),
                Value::Number(19.375)
            ]
        );
        edit(&mut calc, "C1", 0.0);
        assert_eq!(values(&mut calc), dormant);
        edit(&mut calc, "C1", 1.0);
        assert_eq!(values(&mut calc), active);
    }
}
