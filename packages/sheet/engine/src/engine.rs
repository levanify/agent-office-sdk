use std::cell::RefCell;
use std::rc::Rc;

use crate::graph::Graph;
use crate::lines::Lines;
use crate::maths::agree;
use crate::places::Places;
use crate::program::Shape;
use crate::scalar::{Failure, Found, Range, Scalar, Stop, Value};
use crate::store::{DONE, JOINED, NOWHERE, STEP, Store, UNSURE, WAITING, WORKING, scalar_of};
use crate::words::Words;

pub struct Frame {
    pub sheet: u32,
    pub row: u32,
    pub column: u32,
    pub shape: Rc<Shape>,
    pub words: RefCell<Vec<Option<Value>>>,
}
#[derive(PartialEq, Eq)]
pub enum Next {
    Finished,
    Worked,
    Ask(u32),
}
#[derive(Clone, Copy, PartialEq, Eq)]
pub enum Answer {
    Settled,
    Waits,
    Unsettled,
}

#[derive(Default)]
pub struct Engine {
    pub store: Store,
    pub words: Words,
    pub shapes: Vec<Rc<Shape>>,
    pub lines: Lines,
    pub graph: Option<Graph>,
    pub date1904: bool,
    pub legacy_text: bool,
    pub differing: Vec<u32>,
    pub unsure: Vec<u32>,
    pub spare: Vec<Scalar>,
    pub told: Scalar,
    needs: Vec<u32>,
    low: u32,
    here: u32,
    saw_itself: bool,
    is_unsure: bool,
    path: Vec<(u32, u32)>,
    places: Places,
    joined: Vec<u32>,
    from: u32,
    pub order: u32,
}

impl Engine {
    pub fn look(&mut self, id: u32) -> Found<Scalar> {
        if id == NOWHERE {
            return Ok(Scalar::Null);
        }
        let marks = self.store.marks(id);
        if marks & UNSURE != 0 {
            self.is_unsure = true;
        }
        if marks & STEP == DONE {
            return Ok(self.store.value(id));
        }
        if marks & STEP == WAITING {
            self.needs.push(id);
            return Err(Stop::Need);
        }
        if id == self.here {
            self.saw_itself = true;
        } else if let Some(low) = self.places.get(id) {
            self.low = self.low.min(low);
        }
        Ok(self.store.value(id))
    }
    pub fn read(&mut self, range: &Range, down: u32, right: u32) -> Found<Scalar> {
        let id = self.store.id(range.sheet, range.from_row + down, range.from_column + right);
        self.look(id)
    }
    pub fn visit(&mut self, range: &Range, mut take: impl FnMut(Scalar, u32) -> bool) -> Found<()> {
        let (needs, places, low) = (&mut self.needs, &self.places, &mut self.low);
        let (here, saw_itself, is_unsure) = (self.here, &mut self.saw_itself, &mut self.is_unsure);
        let before = needs.len();
        self.store.each_filled(range, |id, marks, bits| {
            if marks & (STEP | UNSURE) != 0 {
                *is_unsure |= marks & UNSURE != 0;
                match marks & STEP {
                    DONE => {}
                    WAITING => {
                        needs.push(id);
                        return true;
                    }
                    _ if id == here => *saw_itself = true,
                    _ => *low = places.get(id).map_or(*low, |its| its.min(*low)),
                }
            }
            needs.len() > before || take(scalar_of(marks, bits), id)
        });
        if needs.len() > before { Err(Stop::Need) } else { Ok(()) }
    }

    pub fn gather(&mut self, range: &Range) -> bool {
        let needs = &mut self.needs;
        let before = needs.len();
        self.store.each_filled(range, |id, marks, _| {
            if marks & STEP == WAITING {
                needs.push(id);
            }
            true
        });
        needs.len() > before
    }

    pub fn next(&mut self) -> Next {
        let Some(&(id, low)) = self.path.last() else { return self.find_next() };
        self.low = low;
        self.here = id;
        self.saw_itself = false;
        self.is_unsure = false;
        match self.work(id) {
            Err(Stop::Later) => return Next::Ask(id),
            Err(Stop::Need) => self.wait(),
            Ok(value) => self.finish(id, Some(value)),
            Err(Stop::Fail(failure)) => self.finish(id, Some(Scalar::Failure(failure))),
        }
        Next::Worked
    }
    fn find_next(&mut self) -> Next {
        let end = (self.store.tiles.len() as u32) << 8;
        while self.from < end {
            let id = self.from;
            self.from += 1;
            if self.store.step(id) == WAITING {
                self.enter(id);
                return Next::Worked;
            }
        }
        self.places.clear();
        Next::Finished
    }
    pub fn answered(&mut self, id: u32, answer: Answer) {
        match answer {
            Answer::Waits => self.wait(),
            Answer::Settled => {
                let told = self.told;
                self.finish(id, None);
                if self.store.marks(id) & UNSURE == 0 {
                    self.store.set_value(id, told);
                }
            }
            Answer::Unsettled => {
                self.is_unsure = true;
                self.finish(id, None);
            }
        }
    }
    fn enter(&mut self, id: u32) {
        let place = self.path.len() as u32;
        self.store.set_step(id, WORKING);
        self.places.insert(id, place);
        self.path.push((id, place));
    }
    fn wait(&mut self) {
        if let Some(top) = self.path.last_mut() {
            top.1 = self.low;
        }
        let mut needs = std::mem::take(&mut self.needs);
        for &need in needs.iter().rev() {
            if self.store.step(need) == WAITING {
                self.enter(need);
            }
        }
        needs.clear();
        self.needs = needs;
    }
    fn doubt(&mut self, id: u32) {
        self.store.add_mark(id, UNSURE);
        self.unsure.push(id);
    }
    fn finish(&mut self, id: u32, found: Option<Scalar>) {
        let (low, place) = (self.low, self.path.len() as u32 - 1);
        self.path.pop();
        if low < place {
            self.store.set_step(id, JOINED);
            self.places.insert(id, low);
            self.joined.push(id);
            if let Some(user) = self.path.last_mut() {
                user.1 = user.1.min(low);
            }
            return;
        }
        self.places.remove(id);
        self.close(id);
        let mut is_circle = self.saw_itself;
        while let Some(&member) = self.joined.last() {
            if self.places.get(member).is_none_or(|its| its < place) {
                break;
            }
            self.joined.pop();
            self.places.remove(member);
            self.close(member);
            self.doubt(member);
            is_circle = true;
        }
        if is_circle || self.is_unsure {
            self.doubt(id);
        } else if let Some(value) = found {
            self.keep(id, value);
        }
    }
    fn close(&mut self, id: u32) {
        self.store.set_step(id, DONE);
        self.order += 1;
        self.store.set_order(id, self.order);
    }
    fn keep(&mut self, id: u32, value: Scalar) {
        let same = match (self.store.value(id), value) {
            (Scalar::Number(a), Scalar::Number(b)) => agree(a, b),
            (a, b) => a == b,
        };
        if !same {
            self.differing.push(id);
        }
        self.store.set_value(id, value);
    }
    fn work(&mut self, id: u32) -> Found<Scalar> {
        let shape = self.shapes[self.store.shape(id) as usize].clone();
        if !shape.ours {
            return Err(Stop::Later);
        }
        let (sheet, row, column) = self.store.place(id);
        let frame = Frame { sheet, row, column, shape, words: Default::default() };
        let value = self.eval(&frame, frame.shape.top)?;
        if frame.shape.arrays && value.many() {
            return Err(Stop::Later);
        }
        Ok(match self.one(&frame, &value)?.finite() {
            Scalar::Null => Scalar::Number(0.0),
            Scalar::Number(0.0) => Scalar::Number(0.0),
            other => other,
        })
    }
    pub fn one(&mut self, frame: &Frame, value: &Value) -> Found<Scalar> {
        match value {
            Value::One(scalar) => Ok(*scalar),
            Value::LeftOut => Ok(Scalar::Null),
            Value::Block(block) => Ok(block.at(0, 0)),
            Value::Range(range) => {
                if range.single() {
                    self.read(range, 0, 0)
                } else if range.columns() == 1 && frame.row >= range.from_row && frame.row <= range.to_row {
                    self.read(range, frame.row - range.from_row, 0)
                } else if range.rows() == 1 && frame.column >= range.from_column && frame.column <= range.to_column {
                    self.read(range, 0, frame.column - range.from_column)
                } else {
                    Ok(Scalar::Failure(Failure::Value))
                }
            }
        }
    }
    pub fn put_formula(&mut self, id: u32, shape: u32) {
        self.store.set_shape(id, shape);
        self.store.set_step(id, WAITING);
    }
}
