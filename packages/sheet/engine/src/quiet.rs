use std::collections::HashSet;

use crate::engine::Engine;
use crate::scalar::{Range, Scalar};
use crate::store::{DONE, NOWHERE, STEP};

const FEW_CELLS: u64 = 48;

#[derive(Clone, Copy, Default)]
pub struct Note {
    is_reached: bool,
    changed: [u64; 4],
}

fn same(a: Scalar, b: Scalar) -> bool {
    match (a, b) {
        (Scalar::Number(a), Scalar::Number(b)) => a == b,
        (a, b) => a == b,
    }
}

impl Engine {
    pub fn note_reached(&mut self, id: u32) {
        self.note_at(id).is_reached = true;
    }
    pub fn note_changed(&mut self, id: u32) {
        let note = self.note_at(id);
        note.is_reached = true;
        note.changed[((id & 255) >> 6) as usize] |= 1 << (id & 63);
    }
    pub fn note_if_changed(&mut self, id: u32, was: Scalar, now: Scalar) {
        if self.change.is_open && !same(was, now) {
            self.note_changed(id);
        }
    }
    fn note_at(&mut self, id: u32) -> &mut Note {
        let at = (id >> 8) as usize;
        if self.change.notes.len() <= at {
            self.change.notes.resize(self.store.tiles.len().max(at + 1), Note::default());
        }
        &mut self.change.notes[at]
    }
    pub fn must_work(&mut self, id: u32) {
        self.change.must.insert(id);
    }
    pub fn reads_also(&mut self, id: u32, range: Range) {
        self.change.also.entry(id).or_default().push(range);
    }
    fn is_forced(&self, id: u32) -> bool {
        self.change.must.contains(&id) || self.later.is_carried(id)
    }
    pub fn stands_still(&self, id: u32) -> bool {
        if !self.change.is_open || self.change.round > 0 || self.is_forced(id) {
            return false;
        }
        let shape = &self.shapes[self.store.shape(id) as usize];
        if shape.shown {
            return false;
        }
        let (sheet, row, column) = self.store.place(id);
        if shape.ours {
            let is_large = |range: Range| range.rows() as u64 * range.columns() as u64 > FEW_CELLS;
            if !shape.references.iter().any(|its| is_large(its.range_from(sheet, row, column))) {
                return false;
            }
        }
        self.reads_nothing_new(id, &HashSet::new())
    }
    fn reads_nothing_new(&self, id: u32, members: &HashSet<u32>) -> bool {
        let (sheet, row, column) = self.store.place(id);
        let shape = &self.shapes[self.store.shape(id) as usize];
        let is_still = |range: &Range| self.is_still(range, members);
        shape.references.iter().all(|its| is_still(&its.range_from(sheet, row, column)))
            && self.change.also.get(&id).is_none_or(|all| all.iter().all(is_still))
    }
    fn is_still(&self, range: &Range, members: &HashSet<u32>) -> bool {
        self.store.tiles_over(range).all(|(number, from, to)| {
            let Some(note) = self.change.notes.get(number as usize).filter(|note| note.is_reached) else {
                return true;
            };
            let tile = &self.store.tiles[number as usize];
            (from.0..=to.0).all(|down| {
                (from.1..=to.1).all(|right| {
                    let at = (down << 4) | right;
                    note.changed[(at >> 6) as usize] >> (at & 63) & 1 == 0
                        && (tile.marks[at as usize] & STEP == DONE || members.contains(&((number << 8) | at)))
                })
            })
        })
    }
    pub fn circle_stands_still(&mut self, members: &[u32]) -> bool {
        if !self.change.is_open || self.change.round > 0 {
            return false;
        }
        let all: HashSet<u32> = members.iter().copied().collect();
        let is_free = |id: &u32| !self.is_forced(*id);
        if !members.iter().all(|id| is_free(id) && self.reads_nothing_new(*id, &all)) {
            return false;
        }
        let shown: Vec<u32> = self.saved.keys().copied().collect();
        for id in shown {
            if self.owner(id).is_some_and(|owner| all.contains(&owner))
                && let Some(was) = self.saved.remove(&id)
            {
                self.store.set_value(id, was);
            }
        }
        true
    }
    pub fn first_reached(&self, members: &mut [u32]) {
        let place = |id: &u32| self.change.places.get(id).copied().unwrap_or(u32::MAX);
        let first = members.iter().enumerate().min_by_key(|(_, id)| place(id));
        if let Some((at, _)) = first {
            members.swap(0, at);
        }
    }
    pub fn note_circle(&mut self, members: &[u32]) {
        for &id in members {
            let was = self.change.was.get(&id).copied();
            if let Some(was) = was {
                self.note_if_changed(id, was, self.store.value(id));
            }
        }
    }
    pub fn in_order(&mut self) {
        if self.change.next == 0 && !self.change.picks {
            let store = &self.store;
            self.change.waiting.sort_by_cached_key(|&id| if id == NOWHERE { 0 } else { store.order(id) });
        }
    }
}
