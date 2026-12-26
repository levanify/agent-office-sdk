use std::collections::{HashMap, HashSet};
use std::rc::Rc;

use crate::engine::Engine;
use crate::scalar::{Block, Failure, Found, Range, Scalar, Stop};
use crate::store::{DONE, NOWHERE, WAITING};

#[derive(Clone, Copy)]
pub struct Written {
    pub rows: u32,
    pub columns: u32,
    pub write: u32,
}
#[derive(Clone, Copy)]
pub enum Size {
    Known(u32, u32),
    Moving,
}
#[derive(Default)]
pub struct Lists {
    owned: HashMap<(u32, u32, u32), u32>,
    ours: HashMap<u32, Written>,
    writes: u32,
    pub undone: u32,
    asks: HashSet<u32>,
    sizes: HashMap<u32, Size>,
    pub is_welcome: bool,
    pub made: Option<Rc<Block>>,
    pub grew: bool,
    pub offered: Option<(u32, Rc<Block>)>,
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
    pub fn had_list(&self, id: u32) -> bool {
        let is_known = matches!(self.lists.sizes.get(&id), Some(&Size::Known(rows, columns)) if rows * columns > 1);
        is_known || self.owns(id) > 0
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
    pub fn offered(&mut self, id: u32) -> Option<Rc<Block>> {
        self.lists.offered.take().filter(|&(its, _)| its == id).map(|(_, block)| block)
    }
    pub fn may_list(&self, id: u32) -> bool {
        self.lists.is_welcome && !self.lists.asks.contains(&id) && !self.change.must.contains(&id)
    }
    pub fn makes_list(&mut self, id: u32, block: Rc<Block>) -> Found<Scalar> {
        let (sheet, row, column) = self.store.place(id);
        let size = block.rows as u64 * block.columns as u64;
        let is_free = self.may_list(id);
        let is_ours = is_free
            && self.owns(id) as u64 + 1 == size
            && (1..size as u32).all(|at| {
                let its = self.store.id(sheet, row + at / block.columns, column + at % block.columns);
                self.owner(its) == Some(id)
            });
        if !is_ours {
            self.lists.grew = is_free;
            self.lists.offered =
                (self.lists.is_welcome && !self.is_unsure() && !self.is_looped()).then_some((id, block));
            return Err(Stop::Later);
        }
        let first = shown(block.values[0]);
        self.lists.made = Some(block);
        Ok(first)
    }
    pub fn show_list(&mut self, id: u32, block: &Block, saves: bool) {
        let (sheet, row, column) = self.store.place(id);
        for (at, &value) in block.values.iter().enumerate().skip(1) {
            let its = self.store.id(sheet, row + at as u32 / block.columns, column + at as u32 % block.columns);
            if saves {
                let was = self.store.value(its);
                self.saved.entry(its).or_insert(was);
            }
            self.store.set_value(its, shown(value));
        }
        self.set_size(id, Some(Size::Known(block.rows, block.columns)));
    }
    pub fn followers(&self, id: u32) -> Option<Vec<u32>> {
        let &Size::Known(rows, columns) = self.lists.sizes.get(&id)? else { return None };
        let (sheet, row, column) = self.store.place(id);
        let all = (1..rows * columns).map(|at| self.store.id(sheet, row + at / columns, column + at % columns));
        let found: Vec<u32> = all.filter(|&its| self.owner(its) == Some(id)).collect();
        if found.len() as u32 + 1 == rows * columns { Some(found) } else { None }
    }
    pub fn list_shown(&self, id: u32) -> Option<Block> {
        let &Size::Known(rows, columns) = self.lists.sizes.get(&id)? else { return None };
        let (sheet, row, column) = self.store.place(id);
        let at = |at: u32| self.store.value(self.store.id(sheet, row + at / columns, column + at % columns));
        Some(Block { rows, columns, values: (0..rows * columns).map(at).collect() })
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
        self.set_size(id, Some(Size::Known(block.rows, block.columns)));
        if self.lists.ours.insert(id, written).is_none() && self.change.is_open {
            self.change.lists.push(id);
        }
    }
    pub fn list_at(&self, id: u32) -> Option<Written> {
        self.lists.ours.get(&id).copied()
    }
    pub fn forget_list(&mut self, id: u32) {
        self.lists.ours.remove(&id);
        self.set_size(id, None);
    }
    pub fn set_size(&mut self, id: u32, size: Option<Size>) {
        let was = match size {
            Some(size) => self.lists.sizes.insert(id, size),
            None => self.lists.sizes.remove(&id),
        };
        if self.change.is_open {
            self.change.sizes.push((id, was));
        }
    }
    pub fn whole_list(&mut self, from: &Range) -> Found<Range> {
        let id = self.store.id(from.sheet, from.from_row, from.from_column);
        if !from.single() || id == NOWHERE || self.store.shape(id) == NOWHERE {
            return Err(Stop::Later);
        }
        let first = self.look(id)?;
        let shape = self.shapes[self.store.shape(id) as usize].clone();
        if shape.plain {
            return Ok(*from);
        }
        let is_known = matches!(self.lists.sizes.get(&id), Some(Size::Known(..)));
        if self.store.step(id) != DONE && !is_known || first == Scalar::Failure(Failure::SPILLED) {
            return Err(Stop::Later);
        }
        match self.lists.sizes.get(&id) {
            Some(&Size::Known(rows, columns)) => {
                Ok(Range { to_row: from.from_row + rows - 1, to_column: from.from_column + columns - 1, ..*from })
            }
            None if shape.ours && shape.arrays && self.owns(id) == 0 => Ok(*from),
            _ => Err(Stop::Later),
        }
    }
}
