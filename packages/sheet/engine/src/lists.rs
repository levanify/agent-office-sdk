use std::collections::{HashMap, HashSet};
use std::rc::Rc;

use crate::engine::Engine;
use crate::scalar::{Block, Found, Range, Scalar, Stop};
use crate::store::{DONE, NOWHERE, WAITING};

#[derive(Clone, Copy)]
pub struct Written {
    pub rows: u32,
    pub columns: u32,
    pub write: u32,
}
#[derive(Default)]
pub struct Lists {
    owned: HashMap<(u32, u32, u32), u32>,
    ours: HashMap<u32, Written>,
    writes: u32,
    pub undone: u32,
    asks: HashSet<u32>,
    pub is_welcome: bool,
    pub made: Option<Rc<Block>>,
}

pub fn shown(value: Scalar) -> Scalar {
    match value.finite() {
        Scalar::Null | Scalar::Number(0.0) => Scalar::Number(0.0),
        other => other,
    }
}

impl Engine {
    fn owner_place(&self, id: u32) -> Option<(u32, u32, u32)> {
        let shape = self.shapes.get(self.store.shape(id) as usize).filter(|shape| shape.shown)?;
        let (sheet, row, column) = self.store.place(id);
        let its = &shape.references[0];
        let at = |own: u32, by: i32| (own as i32 + by) as u32;
        Some((sheet, at(row, its.from_row), at(column, its.from_column)))
    }
    pub fn owner(&self, id: u32) -> Option<u32> {
        if id == NOWHERE {
            return None;
        }
        self.owner_place(id).map(|(sheet, row, column)| self.store.id(sheet, row, column))
    }
    pub fn put_shape(&mut self, id: u32, shape: u32) {
        if let Some(owner) = self.owner_place(id)
            && let Some(count) = self.lists.owned.get_mut(&owner)
        {
            *count -= 1;
        }
        self.store.set_shape(id, shape);
        if let Some(owner) = self.owner_place(id) {
            *self.lists.owned.entry(owner).or_default() += 1;
        }
    }
    pub fn owns(&self, id: u32) -> u32 {
        if self.lists.owned.is_empty() {
            return 0;
        }
        self.lists.owned.get(&self.store.place(id)).copied().unwrap_or(0)
    }
    pub fn ask_where_covered(&mut self, range: &Range) {
        let mut found = Vec::new();
        self.store.each_filled(range, |id, _, _| {
            found.push(id);
            true
        });
        for id in found {
            if let Some(owner) = self.owner(id) {
                self.lists.asks.insert(owner);
            } else if self.owns(id) > 0 {
                self.lists.asks.insert(id);
            }
        }
    }
    pub fn makes_list(&mut self, id: u32, block: Rc<Block>) -> Found<Scalar> {
        let (sheet, row, column) = self.store.place(id);
        let size = block.rows as u64 * block.columns as u64;
        let is_ours = self.lists.is_welcome
            && self.owns(id) as u64 + 1 == size
            && !self.lists.asks.contains(&id)
            && !self.change.must.contains(&id)
            && (1..size as u32).all(|at| {
                let its = self.store.id(sheet, row + at / block.columns, column + at % block.columns);
                self.owner(its) == Some(id)
            });
        if !is_ours {
            return Err(Stop::Later);
        }
        let first = shown(block.values[0]);
        self.lists.made = Some(block);
        Ok(first)
    }
    pub fn spread_list(&mut self, id: u32, block: &Block) {
        let (sheet, row, column) = self.store.place(id);
        let mut is_changed = false;
        for (at, &value) in block.values.iter().enumerate().skip(1) {
            let its = self.store.id(sheet, row + at as u32 / block.columns, column + at as u32 % block.columns);
            let value = shown(value);
            is_changed |= self.store.value(its) != value;
            self.keep(its, value);
            if self.store.step(its) == WAITING {
                self.store.set_step(its, DONE);
            }
        }
        if is_changed && self.change.is_open {
            self.note_changed(id);
        }
        self.lists.writes += 1;
        let written = Written { rows: block.rows, columns: block.columns, write: self.lists.writes };
        if self.lists.ours.insert(id, written).is_none() && self.change.is_open {
            self.change.lists.push(id);
        }
    }
    pub fn list_at(&self, id: u32) -> Option<Written> {
        self.lists.ours.get(&id).copied()
    }
    pub fn forget_list(&mut self, id: u32) {
        self.lists.ours.remove(&id);
    }
}
