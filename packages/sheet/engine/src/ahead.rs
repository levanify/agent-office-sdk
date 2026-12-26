use std::collections::HashSet;

use crate::engine::Engine;
use crate::scalar::Range;
use crate::store::{STEP, WAITING};

const MANY_CELLS: u64 = 256;

#[derive(Default)]
pub struct Ahead {
    asked: HashSet<u32>,
    ready: HashSet<Range>,
}

impl Engine {
    pub fn makes_ready(&mut self, id: u32) -> bool {
        let shape = self.shapes[self.store.shape(id) as usize].clone();
        if shape.ours || shape.references.is_empty() || !self.ahead.asked.insert(id) {
            return false;
        }
        let (sheet, row, column) = self.store.place(id);
        let mut needs = Vec::new();
        for its in &shape.references {
            let range = its.range_from(sheet, row, column);
            let is_large = range.rows() as u64 * range.columns() as u64 >= MANY_CELLS;
            if !is_large || self.ahead.ready.contains(&range) {
                continue;
            }
            let before = needs.len();
            self.store.each_filled(&range, |its, marks, _| {
                if marks & STEP == WAITING && its != id {
                    needs.push(its);
                }
                true
            });
            if needs.len() == before {
                self.ahead.ready.insert(range);
            }
        }
        for &need in needs.iter().rev() {
            self.enter(need);
        }
        !needs.is_empty()
    }
}
