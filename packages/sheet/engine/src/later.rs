use crate::engine::Engine;
use crate::scalar::{Found, Scalar};
use crate::store::{DONE, STEP, UNSURE, WAITING};

#[derive(Default)]
struct Marks(Vec<[u64; 4]>);

impl Marks {
    fn has(&self, id: u32) -> bool {
        self.0.get((id >> 8) as usize).is_some_and(|bits| bits[((id & 255) >> 6) as usize] >> (id & 63) & 1 != 0)
    }
    fn set(&mut self, id: u32, is_on: bool) {
        let at = (id >> 8) as usize;
        if self.0.len() <= at {
            if !is_on {
                return;
            }
            self.0.resize(at + 1, [0; 4]);
        }
        let (word, bit) = (&mut self.0[at][((id & 255) >> 6) as usize], 1u64 << (id & 63));
        *word = if is_on { *word | bit } else { *word & !bit };
    }
}

#[derive(Default)]
pub struct Later {
    pub is_on: bool,
    marks: Marks,
    anew: Marks,
    all: Vec<u32>,
    pub heads: Vec<u32>,
    pub reads: u32,
    pub carried: Vec<u32>,
}

impl Later {
    pub fn has(&self, id: u32) -> bool {
        self.marks.has(id)
    }
    pub fn is_carried(&self, id: u32) -> bool {
        self.anew.has(id)
    }
    pub fn drop_carried(&mut self) {
        self.carried.clear();
        self.anew = Marks::default();
    }
    pub fn count(&self) -> usize {
        self.all.len()
    }
}

impl Engine {
    pub fn look_calmly(&mut self, id: u32) -> Found<Scalar> {
        let hurries = std::mem::take(&mut self.hurries);
        let found = self.look(id);
        self.hurries = hurries;
        self.later.reads += u32::from(self.later.has(id));
        found
    }
    pub fn join_unsure(&mut self, id: u32, is_firm: bool) {
        self.store.add_mark(id, UNSURE);
        self.later.marks.set(id, !is_firm);
    }
    pub fn put_off(&mut self, id: u32) {
        self.join_unsure(id, false);
        self.later.all.push(id);
        if let Some(was) = self.saved.remove(&id) {
            self.store.set_value(id, was);
        }
        if self.change.is_open {
            self.note_changed(id);
        }
    }
    pub fn put_off_head(&mut self, id: u32) {
        if self.store.marks(id) & (STEP | UNSURE) == DONE && self.circle.is_empty() {
            self.put_off(id);
            self.later.heads.push(id);
        }
    }
    pub fn end_later(&mut self) -> Vec<u32> {
        let all = std::mem::take(&mut self.later.all);
        for &id in &all {
            self.store.clear_mark(id, UNSURE);
            self.later.marks.set(id, false);
        }
        for id in std::mem::take(&mut self.later.heads) {
            self.later.marks.set(id, true);
        }
        let mut rest = Vec::with_capacity(all.len());
        for id in all {
            if self.later.has(id) {
                self.later.marks.set(id, false);
            } else {
                rest.push(id);
            }
        }
        rest
    }
    pub fn take_up_later(&mut self) {
        for id in self.end_later() {
            self.take_up(id);
        }
    }
    pub fn carry_over(&mut self) {
        self.later.drop_carried();
        for id in self.end_later() {
            self.later.anew.set(id, true);
            self.later.carried.push(id);
        }
    }
    pub fn take_up_carried(&mut self) {
        for at in 0..self.later.carried.len() {
            let id = self.later.carried[at];
            self.store.clear_mark(id, UNSURE);
            self.take_up(id);
        }
    }
    fn take_up(&mut self, id: u32) {
        if self.store.marks(id) & STEP != WAITING {
            self.wait_again(id);
        }
    }
}
