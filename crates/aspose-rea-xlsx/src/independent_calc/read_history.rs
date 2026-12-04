use super::{refs::Area, Address};
use std::collections::{BTreeMap, BTreeSet};

const COLUMN_LEAVES: u32 = 16_384;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum ReadKind {
    Array,
    Aggregate,
    Criterion,
}

#[derive(Clone, Copy)]
pub(super) enum ReadEffect {
    Area(Area, ReadKind),
    Formula(Address),
}

#[derive(Clone, Copy)]
pub(super) struct ReadCheckpoint {
    observed: usize,
    replay: usize,
}

#[derive(Clone, Debug)]
struct Observation {
    owner: Address,
    area: Area,
    kind: ReadKind,
    includes_contained_areas: bool,
}

#[derive(Debug)]
pub(super) struct ReadPrefix {
    observations: Vec<Observation>,
    replayed: Vec<Address>,
}

#[derive(Default)]
pub(super) struct ReadHistory {
    observed: Vec<Observation>,
    by_column: BTreeMap<(usize, u32), Vec<usize>>,
    effects: BTreeMap<Address, Vec<ReadEffect>>,
    replayed: BTreeSet<Address>,
    replay_order: Vec<Address>,
    consumers: BTreeSet<Address>,
}

impl ReadHistory {
    pub(super) fn start_pass(&mut self) -> impl Iterator<Item = Address> + '_ {
        self.observed.clear();
        self.by_column.clear();
        self.replayed.clear();
        self.replay_order.clear();
        self.consumers.iter().copied()
    }

    pub(super) fn checkpoint(&self) -> ReadCheckpoint {
        ReadCheckpoint {
            observed: self.observed.len(),
            replay: self.replay_order.len(),
        }
    }

    pub(super) fn suspend(&self, checkpoint: ReadCheckpoint) -> ReadPrefix {
        ReadPrefix {
            observations: self.observed[checkpoint.observed..].to_vec(),
            replayed: self.replay_order[checkpoint.replay..].to_vec(),
        }
    }

    pub(super) fn restore(&mut self, prefix: &ReadPrefix) {
        for observation in &prefix.observations {
            self.push_observation(observation.clone());
        }
        for &address in &prefix.replayed {
            self.mark_replayed(address);
        }
    }

    pub(super) fn position(&self) -> usize {
        self.observed.len()
    }

    pub(super) fn rewind(&mut self, checkpoint: ReadCheckpoint) -> Vec<Address> {
        while self.observed.len() > checkpoint.observed {
            let read = self.observed.pop().expect("observed area");
            column_blocks(read.area, |block| {
                let bucket = self.by_column.get_mut(&block).expect("area column block");
                bucket.pop();
                if bucket.is_empty() {
                    self.by_column.remove(&block);
                }
            });
        }
        let rolled_back = self.replay_order.split_off(checkpoint.replay);
        for address in &rolled_back {
            self.replayed.remove(address);
        }
        rolled_back
    }

    pub(super) fn matches_before_or_during(
        &self,
        area: Area,
        owner: Address,
        frame_start: usize,
        start: usize,
    ) -> (bool, bool) {
        let eligible = |index, read: &Observation| {
            read.owner != owner || index < start || read.kind != ReadKind::Array
        };
        let local = self.observed[frame_start..]
            .iter()
            .enumerate()
            .rev()
            .any(|(offset, read)| {
                read.owner == owner
                    && eligible(frame_start + offset, read)
                    && (area.matches_prior_read_for_blanks(read.area)
                        || read.kind == ReadKind::Criterion && read.area.covers(area))
            });
        if local {
            return (true, true);
        }
        (
            self.any_read(area, |index, read| {
                eligible(index, read) && read.matches(area)
            }),
            false,
        )
    }

    fn any_read(&self, area: Area, test: impl Fn(usize, &Observation) -> bool) -> bool {
        let (sheet, left, right) = area.column_span();
        // A matching rectangle overlaps at least half of the target cells.
        // Its overlapping columns must include one of these sample columns.
        let step = (area.count() / 2).div_ceil(area.height() as u64).max(1) as u32;
        for column in (left + step - 1..=right).step_by(step as usize) {
            let mut node = COLUMN_LEAVES + column - 1;
            while node != 0 {
                if self.by_column.get(&(sheet, node)).is_some_and(|items| {
                    items
                        .iter()
                        .rev()
                        .any(|&index| test(index, &self.observed[index]))
                }) {
                    return true;
                }
                node /= 2;
            }
        }
        false
    }

    pub(super) fn observe(&mut self, owner: Address, area: Area, kind: ReadKind) {
        let includes_contained_areas =
            kind == ReadKind::Criterion || self.any_read(area, |_, read| read.matches(area));
        self.push_observation(Observation {
            owner,
            area,
            kind,
            includes_contained_areas,
        });
    }

    fn push_observation(&mut self, observation: Observation) {
        let index = self.observed.len();
        column_blocks(observation.area, |block| {
            self.by_column.entry(block).or_default().push(index);
        });
        self.observed.push(observation);
    }

    pub(super) fn has_effects(&self, address: Address) -> bool {
        self.effects.contains_key(&address)
    }

    pub(super) fn is_consumer(&self, address: Address) -> bool {
        self.consumers.contains(&address)
    }

    fn mark_replayed(&mut self, address: Address) -> bool {
        if self.replayed.insert(address) {
            self.replay_order.push(address);
            true
        } else {
            false
        }
    }

    pub(super) fn finish_formula(
        &mut self,
        address: Address,
        effects: Vec<ReadEffect>,
        consumes_history: bool,
    ) {
        if consumes_history {
            self.consumers.insert(address);
        } else {
            self.consumers.remove(&address);
        }
        if effects.is_empty() {
            self.effects.remove(&address);
        } else {
            self.effects.insert(address, effects);
            self.mark_replayed(address);
        }
    }

    pub(super) fn replay_memo(&mut self, address: Address) {
        if !self.has_effects(address) || !self.mark_replayed(address) {
            return;
        }
        // Replay raw reads in their original order and qualify them against the
        // current pass. Multiple references to one cached formula execute once.
        let mut pending = vec![(address, 0)];
        while let Some((owner, position)) = pending.last_mut() {
            let address = *owner;
            let Some(effect) = self.effects[owner].get(*position).copied() else {
                pending.pop();
                continue;
            };
            *position += 1;
            match effect {
                ReadEffect::Area(area, kind) => self.observe(address, area, kind),
                ReadEffect::Formula(provider)
                    if self.has_effects(provider) && self.mark_replayed(provider) =>
                {
                    pending.push((provider, 0));
                }
                ReadEffect::Formula(_) => {}
            }
        }
    }

    pub(super) fn discard(&mut self, invalidated: &BTreeSet<Address>) {
        for address in invalidated {
            self.effects.remove(address);
            self.consumers.remove(address);
            self.replayed.remove(address);
        }
    }

    pub(super) fn discard_all_memo(&mut self) {
        self.effects.clear();
        self.consumers.clear();
        self.replayed.clear();
        self.replay_order.clear();
    }
}

impl Observation {
    fn matches(&self, area: Area) -> bool {
        (self.includes_contained_areas && self.area.covers(area))
            || area.matches_prior_read_for_blanks(self.area)
    }
}

fn column_blocks(area: Area, mut visit: impl FnMut((usize, u32))) {
    let (sheet, first, last) = area.column_span();
    let mut left = COLUMN_LEAVES + first - 1;
    let mut right = COLUMN_LEAVES + last;
    while left < right {
        if left % 2 != 0 {
            visit((sheet, left));
            left += 1;
        }
        if right % 2 != 0 {
            right -= 1;
            visit((sheet, right));
        }
        left /= 2;
        right /= 2;
    }
}
