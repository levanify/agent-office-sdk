use std::collections::{HashMap, HashSet};

use crate::engine::{Engine, Next};
use crate::graph::Box4;
use crate::lists::Size;
use crate::quiet::Note;
use crate::scalar::{Range, Scalar};
use crate::store::{DONE, NOWHERE, STEP, THEIRS, UNSURE, WAITING};

const MOST_ROUNDS: usize = 200;

#[derive(Default)]
pub struct Change {
    pub is_open: bool,
    touched: Vec<(u32, u32, u32)>,
    pub before: Vec<(u32, Scalar)>,
    pub most_rounds: u32,
    pub places: HashMap<u32, u32>,
    pub enough: f64,
    fresh: Vec<(u32, Box4)>,
    pub waiting: Vec<u32>,
    pub picks: bool,
    shapes: Vec<(u32, u32, bool)>,
    pub round: u32,
    pub next: usize,
    unsure_before: usize,
    pub was: HashMap<u32, Scalar>,
    again: usize,
    pub notes: Vec<Note>,
    pub must: HashSet<u32>,
    pub also: HashMap<u32, Vec<Range>>,
    pub lists: Vec<u32>,
    pub sizes: Vec<(u32, Option<Size>)>,
}

fn same(a: Scalar, b: Scalar) -> bool {
    match (a, b) {
        (Scalar::Number(a), Scalar::Number(b)) => a == b,
        (a, b) => a == b,
    }
}

impl Engine {
    pub fn begin_change(&mut self, most_rounds: u32, enough: f64) {
        self.lines.clear();
        self.steps.clear();
        self.start_again();
        self.change =
            Change { is_open: true, unsure_before: self.unsure.len(), most_rounds, enough, ..Change::default() };
    }
    pub fn touch(&mut self, sheet: u32, row: u32, column: u32) {
        let id = self.store.id(sheet, row, column);
        if id != NOWHERE && self.store.shape(id) != NOWHERE {
            self.must_work(id);
            self.note_changed(id);
            if !self.wait_again(id) {
                return;
            }
        } else {
            self.change.touched.push((sheet, row, column));
            if id != NOWHERE {
                self.note_changed(id);
            }
        }
        self.change.fresh.push((sheet, Box4::one(row, column)));
    }
    pub fn wait_again(&mut self, id: u32) -> bool {
        if self.store.marks(id) & STEP == WAITING {
            return false;
        }
        self.store.set_step(id, WAITING);
        self.note_reached(id);
        if !self.change.picks || self.can_be_list(id) {
            self.change.waiting.push(id);
        }
        self.note_before(id);
        true
    }
    fn can_be_list(&self, id: u32) -> bool {
        self.shapes.get(self.store.shape(id) as usize).is_some_and(|shape| shape.arrays)
    }
    pub fn only_wanted(&mut self) {
        self.change.picks = true;
    }
    pub fn want(&mut self, id: u32) {
        if id != NOWHERE {
            self.change.waiting.push(id);
        }
    }
    fn note_before(&mut self, id: u32) {
        let was = self.store.value(id);
        if self.change.round > 0 {
            if self.change.was.contains_key(&id) {
                return;
            }
            self.change.was.insert(id, was);
        }
        self.change.before.push((id, was));
    }
    pub fn next_round(&mut self) {
        self.know_before();
        self.lines.clear();
        self.steps.clear();
        self.start_again();
        self.change.round += 1;
        self.change.next = 0;
        self.change.touched.clear();
        self.change.waiting.clear();
        self.take_up_later();
    }
    pub fn reshape(&mut self, id: u32, shape: u32, value: Scalar) {
        if self.graph.is_none() {
            self.graph = Some(self.taken_graph());
        }
        self.note_before(id);
        self.change.shapes.push((id, self.store.shape(id), self.store.marks(id) & THEIRS != 0));
        self.store.clear_mark(id, THEIRS | UNSURE);
        self.put_shape(id, shape);
        self.store.set_value(id, value);
        self.store.set_step(id, DONE);
        self.note_changed(id);
        let (sheet, row, column) = self.store.place(id);
        self.change.touched.push((sheet, row, column));
        self.change.fresh.push((sheet, Box4::one(row, column)));
        self.stretch_to(id);
    }
    pub fn stretch_to(&mut self, id: u32) {
        let (_, row, column) = self.store.place(id);
        if let Some(owner) = self.owner(id)
            && let Some(graph) = &mut self.graph
        {
            let (_, from_row, from_column) = self.store.place(owner);
            graph.stretch(owner, row + 1 - from_row, column + 1 - from_column);
        }
    }
    pub fn touch_reader(&mut self, sheet: u32, row: u32, column: u32, range: Range) {
        let id = self.store.id(sheet, row, column);
        if id == NOWHERE || self.store.shape(id) == NOWHERE {
            self.touch(sheet, row, column);
            return;
        }
        self.reads_also(id, range);
        if self.wait_again(id) {
            self.change.fresh.push((sheet, Box4::one(row, column)));
        }
    }
    pub fn reach(&mut self, most: usize) -> bool {
        let graph = self.taken_graph();
        let (mut is_fine, mut found) = (true, Vec::new());
        while is_fine && let Some((sheet, area)) = self.change.fresh.pop() {
            found.clear();
            graph.reached_from(&self.shapes, sheet, area, |sheet, shape, reached| found.push((sheet, shape, reached)));
            for &(sheet, shape, reached) in &found {
                is_fine = is_fine && self.reach_all(sheet, reached, None, shape);
            }
            if graph.has_lists() {
                area.each(|row, column| {
                    let owner = self.store.id(sheet, row, column);
                    if let Some(list) = graph.list_of(owner, row, column) {
                        is_fine = is_fine && self.reach_all(sheet, list, Some(owner), NOWHERE);
                    }
                });
            }
            is_fine = is_fine && self.change.before.len() <= most;
        }
        self.graph = Some(graph);
        is_fine
    }
    fn reach_all(&mut self, sheet: u32, area: Box4, owner: Option<u32>, shape: u32) -> bool {
        let mut above: Option<Box4> = None;
        for row in area.from_row..=area.to_row {
            let mut here: Option<Box4> = None;
            for column in area.from_column..=area.to_column {
                let id = self.store.id(sheet, row, column);
                let its = if id == NOWHERE { NOWHERE } else { self.store.shape(id) };
                let is_other = if owner.is_some() { self.owner(id) != owner } else { its != shape };
                if its == NOWHERE || is_other {
                    continue;
                }
                let marks = self.store.marks(id);
                if marks & THEIRS != 0 || marks & STEP == WAITING {
                    continue;
                }
                if marks & UNSURE != 0 {
                    return false;
                }
                self.wait_again(id);
                match &mut here {
                    Some(run) if run.to_column + 1 == column => run.to_column = column,
                    _ => {
                        self.change.fresh.extend(here.take().map(|run| (sheet, run)));
                        here = Some(Box4::one(row, column));
                    }
                }
            }
            match (&mut above, here) {
                (Some(known), Some(run)) if known.to_row + 1 == row && known.stands_on(run) => known.to_row = row,
                (_, None) => {}
                (_, Some(run)) => self.change.fresh.extend(above.replace(run).map(|run| (sheet, run))),
            }
        }
        self.change.fresh.extend(above.map(|run| (sheet, run)));
        true
    }
    pub fn is_touched(&self, range: &Range) -> bool {
        let area = Box4 {
            from_row: range.from_row,
            from_column: range.from_column,
            to_row: range.to_row,
            to_column: range.to_column,
        };
        if self.change.touched.iter().any(|&(sheet, row, column)| sheet == range.sheet && area.meets(row, column)) {
            return true;
        }
        let mut found = false;
        self.store.each_filled(range, |_, marks, _| {
            found = marks & STEP == WAITING;
            !found
        });
        found
    }
    pub fn next_changing(&mut self) -> Next {
        self.in_order();
        while let Some(&id) = self.change.waiting.get(self.change.next) {
            self.change.next += 1;
            if self.store.step(id) == WAITING {
                self.enter(id);
                return Next::Worked;
            }
        }
        Next::Finished
    }
    fn know_before(&mut self) {
        if self.change.was.is_empty() {
            self.change.was = self.change.before.iter().copied().collect();
            self.change.places = self.change.before.iter().enumerate().map(|(at, (id, _))| (*id, at as u32)).collect();
        }
    }
    pub fn was_reached(&mut self, id: u32) -> bool {
        self.know_before();
        self.change.was.contains_key(&id)
    }
    pub fn values_before(&mut self, ids: &[u32]) {
        self.know_before();
        for id in ids {
            if let Some(&was) = self.change.was.get(id) {
                self.store.set_value(*id, was);
            }
        }
    }
    pub fn goes_round_again(&mut self, members: &[u32]) -> bool {
        self.change.again += 1;
        let needs: Vec<u32> = self.needs.drain(..).filter(|&id| self.store.step(id) == WAITING).collect();
        if !self.change.is_open || needs.is_empty() || self.change.again > MOST_ROUNDS {
            return false;
        }
        for &id in members {
            self.store.set_step(id, WAITING);
        }
        self.enter(members[0]);
        for id in needs {
            self.enter(id);
        }
        true
    }
    pub fn grew_unsure(&self) -> bool {
        self.unsure.len() > self.change.unsure_before
    }
    pub fn changed(&self) -> Vec<u64> {
        let mut found = Vec::new();
        for &(id, was) in &self.change.before {
            let now = self.store.value(id);
            if !same(was, now) || self.later.is_carried(id) {
                let ((sheet, row, column), (tag, bits)) = (self.store.place(id), now.pack());
                found.extend([((sheet as u64) << 48) | ((column as u64) << 32) | row as u64, tag as u64, bits]);
            }
        }
        found
    }
    pub fn end_change(&mut self, keep: bool) -> usize {
        let change = std::mem::take(&mut self.change);
        self.end_later();
        if keep {
            self.later.drop_carried();
        } else {
            for &(id, shape, is_theirs) in change.shapes.iter().rev() {
                self.put_shape(id, shape);
                if is_theirs {
                    self.store.add_mark(id, THEIRS);
                }
            }
            for &(id, was) in change.before.iter().rev() {
                self.store.set_step(id, DONE);
                self.store.clear_mark(id, UNSURE);
                self.store.set_value(id, was);
            }
            self.unsure.truncate(change.unsure_before);
            self.lists.undone += 1;
            for id in change.lists {
                self.forget_list(id);
            }
            for (id, size) in change.sizes.into_iter().rev() {
                self.set_size(id, size);
            }
        }
        self.start_again();
        self.lines.clear();
        self.steps.clear();
        change.before.len()
    }
}
