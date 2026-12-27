use std::ffi::c_void;
use std::rc::Rc;

use crate::engine::{Engine, Frame};
use crate::functions::Function;
use crate::inputs::{Given, Kind, Slot};
use crate::scalar::{Block, Found, Scalar, Stop, Value};

#[link(wasm_import_module = "host")]
unsafe extern "C" {
    fn lend(engine: *mut c_void, words: usize) -> i32;
}
const KINDS: [Kind; 9] = [
    Kind::Number,
    Kind::Strict,
    Kind::Text,
    Kind::Truth,
    Kind::Value,
    Kind::Values,
    Kind::Array,
    Kind::Arrays,
    Kind::Range,
];
const STEPS_IN_WORK: f64 = 40.0;
const ABSENT: u64 = 0;
const ONE: u64 = 1;
const LEFT_OUT: u64 = 2;
const RANGE: u64 = 3;
const BLOCK: u64 = 4;

pub struct Lent {
    pub number: u32,
    pub gives_list: bool,
    pub slots: Box<[Slot]>,
}
impl Lent {
    pub fn slot(from: i32) -> Option<Slot> {
        let kind = *KINDS.get(usize::try_from(from >> 1).ok()?)?;
        Some(Slot { kind, is_skipped: from & 1 != 0 })
    }
}

#[derive(Clone, Copy)]
pub enum Called<'a> {
    Ours(Function, Option<&'a Lent>),
    Lent(&'a Lent),
}
impl Called<'_> {
    pub fn takes(&self, at: usize) -> Kind {
        match self {
            Called::Ours(function, _) => function.takes(at),
            Called::Lent(lent) => lent.slots[at].kind,
        }
    }
    pub fn may_skip(&self, at: usize) -> bool {
        match self {
            Called::Ours(Function::Row | Function::Column, _) => true,
            Called::Ours(Function::SumIf | Function::AverageIf, _) => at == 2,
            Called::Ours(..) => false,
            Called::Lent(lent) => lent.slots[at].is_skipped,
        }
    }
    pub fn gives_list(&self) -> bool {
        match self {
            Called::Ours(function, _) => function.gives_list(),
            Called::Lent(lent) => lent.gives_list,
        }
    }
    pub fn goes_apart(&self) -> bool {
        match self {
            Called::Ours(function, _) => function.goes_apart(),
            Called::Lent(lent) => lent.slots.iter().any(|slot| slot.kind.is_one()),
        }
    }
}

fn put(words: &mut Vec<u64>, value: Scalar) {
    let (tag, bits) = value.pack();
    words.extend([tag as u64, bits]);
}

impl Engine {
    pub fn call(&mut self, frame: &Frame, called: Called, inputs: &[u32], arrays: bool) -> Found<Value> {
        if let Called::Ours(function, twin) = called {
            match self.at_once(frame, function, inputs, arrays) {
                Err(Stop::Many) => {}
                Err(Stop::Instead) => {
                    return match twin.map(Called::Lent) {
                        Some(lent) if arrays && lent.goes_apart() => self.each_apart(frame, lent, inputs),
                        Some(lent) => self.call_once(frame, lent, inputs, arrays),
                        None => Err(Stop::Later),
                    };
                }
                found => return found,
            }
        }
        if arrays && called.goes_apart() {
            return self.each_apart(frame, called, inputs);
        }
        self.call_once(frame, called, inputs, arrays)
    }
    pub fn call_once(&mut self, frame: &Frame, called: Called, inputs: &[u32], arrays: bool) -> Found<Value> {
        match called {
            Called::Lent(lent) => self.lend(frame, lent, inputs),
            Called::Ours(function, twin) => match self.work_function(frame, function, inputs, arrays) {
                Err(Stop::Instead) => self.instead_of(frame, twin, inputs),
                found => found,
            },
        }
    }
    fn instead_of(&mut self, frame: &Frame, twin: Option<&Lent>, inputs: &[u32]) -> Found<Value> {
        twin.map_or(Err(Stop::Later), |lent| self.lend(frame, lent, inputs))
    }
    fn lend(&mut self, frame: &Frame, lent: &Lent, inputs: &[u32]) -> Found<Value> {
        let given = self.givens(frame, |at| lent.slots[at].whole(), inputs)?;
        let place = [frame.sheet, frame.row, frame.column, frame.shape.plain as u32];
        let mut words: Vec<u64> = vec![lent.number as u64, given.len() as u64];
        words.extend(place.map(u64::from));
        for its in &given {
            self.pack(&mut words, its)?;
        }
        self.spend(words.len() as u32 + 64)?;
        let room = crate::room(words.len());
        unsafe { std::ptr::copy_nonoverlapping(words.as_ptr(), room, words.len()) };
        let count = unsafe { lend((&raw mut *self).cast(), words.len()) };
        if count <= 0 {
            return Err(Stop::Later);
        }
        let room = crate::room(count as usize);
        let found = unsafe { std::slice::from_raw_parts(room, count as usize) };
        let (rows, columns) = (found[0] as u32, found[1] as u32);
        let mut values = found[3..].chunks_exact(2).map(|its| Scalar::unpack(its[0] as u8, its[1]));
        self.spend((f64::from_bits(found[2]) * STEPS_IN_WORK) as u32)?;
        if rows == 0 {
            return Ok(Value::One(values.next().unwrap_or(Scalar::Null)));
        }
        Ok(Value::Block(Rc::new(Block { rows, columns, values: values.collect() })))
    }
    fn pack(&mut self, words: &mut Vec<u64>, given: &Given) -> Found<()> {
        let block = |words: &mut Vec<u64>, block: &Block| {
            words.extend([BLOCK, block.rows as u64, block.columns as u64]);
            block.values.iter().for_each(|&value| put(words, value));
        };
        let one = match given {
            Given::Absent => {
                words.push(ABSENT);
                return Ok(());
            }
            Given::Number(n) => Scalar::Number(*n),
            Given::Truth(b) => Scalar::Truth(*b),
            Given::Text(text) => self.written(text)?,
            Given::One(value) | Given::Value(Value::One(value)) => *value,
            Given::Value(Value::LeftOut) => {
                words.push(LEFT_OUT);
                return Ok(());
            }
            Given::Value(Value::Range(range)) => {
                self.visit(range, |_, _| true)?;
                let its = [range.sheet, range.from_row, range.from_column, range.to_row, range.to_column];
                words.push(RANGE);
                words.extend(its.map(u64::from));
                return Ok(());
            }
            Given::Block(its) | Given::Value(Value::Block(its)) => {
                block(words, its);
                return Ok(());
            }
            Given::Value(Value::Lambda(_)) | Given::Lambda(_) | Given::Later(_) => return Err(Stop::Later),
        };
        words.push(ONE);
        put(words, one);
        Ok(())
    }
}
