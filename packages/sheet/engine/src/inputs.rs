use std::rc::Rc;

use crate::engine::{Engine, Frame};
use crate::functions::Function;
use crate::lent::Called;
use crate::scalar::{Block, Failure, Found, Lambda, Scalar, Stop, Value};

#[derive(Clone, Copy, PartialEq, Eq)]
pub enum Kind {
    Number,
    Strict,
    Text,
    Truth,
    Value,
    Values,
    Array,
    Arrays,
    Range,
    Lambda,
    Later,
}
impl Kind {
    pub fn is_one(self) -> bool {
        matches!(self, Kind::Number | Kind::Strict | Kind::Text | Kind::Truth | Kind::Value)
    }
}
#[derive(Clone, Copy)]
pub struct Slot {
    pub kind: Kind,
    pub is_skipped: bool,
}
impl Slot {
    pub fn whole(self) -> Self {
        Slot { kind: if self.kind == Kind::Array { Kind::Arrays } else { self.kind }, ..self }
    }
}
pub const fn take(kind: Kind) -> Slot {
    Slot { kind, is_skipped: false }
}
pub const fn skip(kind: Kind) -> Slot {
    Slot { kind, is_skipped: true }
}
pub type Work = fn(&mut Engine, &Frame, Function, &Inputs) -> Found<Value>;
pub struct Spec {
    pub takes: &'static [Slot],
    pub gives_list: bool,
    pub work: Work,
}
impl Spec {
    pub fn slot(&self, at: usize) -> Slot {
        self.takes[at.min(self.takes.len() - 1)]
    }
}

pub enum Given {
    Absent,
    One(Scalar),
    Number(f64),
    Truth(bool),
    Text(Rc<str>),
    Value(Value),
    Block(Rc<Block>),
    Lambda(Rc<Lambda>),
    Later(u32),
}
pub struct Inputs(pub Vec<Given>);
impl Inputs {
    pub fn number(&self, at: usize, otherwise: f64) -> f64 {
        self.number_at(at).unwrap_or(otherwise)
    }
    pub fn number_at(&self, at: usize) -> Option<f64> {
        if let Some(Given::Number(n)) = self.0.get(at) { Some(*n) } else { None }
    }
    pub fn truth(&self, at: usize, otherwise: bool) -> bool {
        if let Some(Given::Truth(b)) = self.0.get(at) { *b } else { otherwise }
    }
    pub fn text(&self, at: usize) -> Rc<str> {
        if let Some(Given::Text(text)) = self.0.get(at) { text.clone() } else { "".into() }
    }
    pub fn one(&self, at: usize, otherwise: Scalar) -> Scalar {
        if let Some(Given::One(value)) = self.0.get(at) { *value } else { otherwise }
    }
    pub fn value(&self, at: usize) -> Value {
        self.value_at(at).unwrap_or(Value::LeftOut)
    }
    pub fn value_at(&self, at: usize) -> Option<Value> {
        if let Some(Given::Value(value)) = self.0.get(at) { Some(value.clone()) } else { None }
    }
    pub fn block(&self, at: usize) -> Rc<Block> {
        self.block_at(at).unwrap_or_else(|| Rc::new(Block { rows: 1, columns: 1, values: vec![Scalar::Null] }))
    }
    pub fn block_at(&self, at: usize) -> Option<Rc<Block>> {
        if let Some(Given::Block(block)) = self.0.get(at) { Some(block.clone()) } else { None }
    }
    pub fn blocks_from(&self, at: usize) -> Vec<Rc<Block>> {
        (at..self.0.len()).filter_map(|at| self.block_at(at)).collect()
    }
    pub fn lambda(&self, at: usize) -> Rc<Lambda> {
        match self.0.get(at) {
            Some(Given::Lambda(lambda)) => lambda.clone(),
            _ => Rc::new(Lambda { slots: Box::new([]), least: usize::MAX, body: 0, words: Vec::new() }),
        }
    }
    pub fn last_lambda(&self) -> Option<Rc<Lambda>> {
        if let Some(Given::Value(Value::Lambda(lambda))) = self.0.last() { Some(lambda.clone()) } else { None }
    }
    pub fn values_before_last(&self) -> Vec<Value> {
        (0..self.0.len() - 1).map(|at| self.value(at)).collect()
    }
    pub fn later(&self, at: usize) -> Option<u32> {
        if let Some(Given::Later(node)) = self.0.get(at) { Some(*node) } else { None }
    }
}

impl Engine {
    pub fn general(&mut self, frame: &Frame, function: Function, spec: &'static Spec, inputs: &[u32]) -> Found<Value> {
        let given = self.givens(frame, |at| spec.slot(at), inputs)?;
        (spec.work)(self, frame, function, &Inputs(given))
    }
    pub fn givens(&mut self, frame: &Frame, slot: impl Fn(usize) -> Slot, inputs: &[u32]) -> Found<Vec<Given>> {
        let mut given = Vec::with_capacity(inputs.len());
        for (at, &input) in inputs.iter().enumerate() {
            let slot = slot(at);
            if slot.kind == Kind::Later {
                given.push(Given::Later(input));
                continue;
            }
            let value = self.eval(frame, input)?;
            if slot.is_skipped && matches!(value, Value::LeftOut) {
                given.push(Given::Absent);
                continue;
            }
            if slot.kind == Kind::Strict && matches!(&value, Value::Range(range) if !range.single()) {
                return Err(Stop::Fail(Failure::Value));
            }
            given.push(match slot.kind {
                Kind::Values | Kind::Arrays => Given::Value(value),
                Kind::Array => Given::Block(self.block(frame, &value)?),
                Kind::Range => match value {
                    Value::Range(_) => Given::Value(value),
                    Value::One(Scalar::Failure(failure)) => return Err(Stop::Fail(failure)),
                    _ => return Err(Stop::Fail(Failure::Value)),
                },
                Kind::Lambda => match value {
                    Value::Lambda(lambda) => Given::Lambda(lambda),
                    Value::One(Scalar::Failure(failure)) => return Err(Stop::Fail(failure)),
                    _ => return Err(Stop::Fail(Failure::Value)),
                },
                kind => {
                    let one = self.one(frame, &value)?;
                    self.converted(kind, one)?
                }
            });
        }
        Ok(given)
    }
    fn converted(&mut self, kind: Kind, value: Scalar) -> Found<Given> {
        Ok(match kind {
            Kind::Strict if matches!(value, Scalar::Truth(_)) => {
                return Err(Stop::Fail(Failure::Value));
            }
            Kind::Number | Kind::Strict => Given::Number(self.number(value)?),
            Kind::Truth => Given::Truth(self.truth(value)?),
            Kind::Text => Given::Text(self.text(value)?.into()),
            _ => Given::One(value),
        })
    }
    pub fn each_apart(&mut self, frame: &Frame, called: Called, inputs: &[u32]) -> Found<Value> {
        let base = frame.given.borrow().len();
        let mut wide = Vec::new();
        for (at, &input) in inputs.iter().enumerate() {
            let kind = called.takes(at);
            if kind == Kind::Later {
                frame.given.borrow_mut().push((input, None));
                continue;
            }
            let value = self.eval(frame, input);
            if value.is_err() {
                frame.given.borrow_mut().truncate(base);
            }
            let value = value?;
            let is_wide = kind.is_one() && value.many() && !(called.gives_list() && value.holds_one());
            let stops = match (&value, kind) {
                (Value::Range(range), Kind::Strict) if !range.single() => Some(Failure::Value),
                (Value::LeftOut, Kind::Range) if called.may_skip(at) => None,
                (Value::Range(_) | Value::Block(_), Kind::Range) => None,
                (Value::One(Scalar::Failure(failure)), Kind::Range) => Some(*failure),
                (_, Kind::Range) => Some(Failure::Value),
                _ => None,
            };
            if let Some(failure) = stops {
                let before = frame.given.borrow_mut().split_off(base);
                if wide.is_empty() {
                    self.all_convert(frame, called, before)?;
                }
                return Err(Stop::Fail(failure));
            }
            if is_wide {
                wide.push((frame.given.borrow().len(), value.clone()));
            }
            frame.given.borrow_mut().push((input, Some(value)));
        }
        let found = self.all_apart(frame, called, inputs, &wide);
        frame.given.borrow_mut().truncate(base);
        found
    }
    fn all_convert(&mut self, frame: &Frame, called: Called, given: Vec<(u32, Option<Value>)>) -> Found<()> {
        for (at, (_, value)) in given.into_iter().enumerate() {
            if let (kind @ (Kind::Number | Kind::Strict | Kind::Text | Kind::Truth), Some(value)) =
                (called.takes(at), value)
            {
                let one = self.one(frame, &value)?;
                self.converted(kind, one)?;
            }
        }
        Ok(())
    }
    fn all_apart(&mut self, frame: &Frame, called: Called, inputs: &[u32], wide: &[(usize, Value)]) -> Found<Value> {
        if wide.is_empty() {
            return self.call_once(frame, called, inputs, true);
        }
        let base = wide[0].0.min(frame.given.borrow().len());
        let first = frame.given.borrow().len() - inputs.len();
        for at in 0..base - first {
            let kind = called.takes(at);
            let known = frame.given.borrow()[first + at].1.clone();
            if let Some(value) = known.filter(|_| kind.is_one() && kind != Kind::Value) {
                let one = self.one(frame, &value)?;
                self.converted(kind, one)?;
            }
        }
        let mut blocks = Vec::with_capacity(wide.len());
        for (_, value) in wide {
            blocks.push(self.block(frame, value)?);
        }
        let rows = blocks.iter().map(|b| b.rows).max().unwrap_or(1);
        let columns = blocks.iter().map(|b| b.columns).max().unwrap_or(1);
        let mut values = Vec::with_capacity((rows * columns) as usize);
        let mut waits = false;
        let mut larger: Vec<(usize, Rc<Block>)> = Vec::new();
        self.spend((rows * columns).saturating_mul(4))?;
        for row in 0..rows {
            for column in 0..columns {
                for ((at, _), block) in wide.iter().zip(&blocks) {
                    frame.given.borrow_mut()[*at].1 = Some(Value::One(crate::formula::pick(block, row, column)));
                }
                let found = match crate::formula::settled(self.call_once(frame, called, inputs, true)) {
                    Err(Stop::Many) => return Err(Stop::Later),
                    Err(Stop::Need) => {
                        waits = true;
                        continue;
                    }
                    other => other?,
                };
                let value = match &found {
                    Value::Block(block) if called.gives_list() || found.holds_one() => block.at(0, 0),
                    Value::Range(range) if called.gives_list() => match self.read(range, 0, 0) {
                        Err(Stop::Need) => {
                            waits = true;
                            continue;
                        }
                        other => other?,
                    },
                    Value::Range(range) if !range.single() => {
                        larger.push((values.len(), self.block(frame, &found)?));
                        Scalar::Null
                    }
                    Value::Block(block) => {
                        larger.push((values.len(), block.clone()));
                        Scalar::Null
                    }
                    other => self.one(frame, other)?,
                };
                values.push(value);
            }
        }
        if waits {
            return Err(Stop::Need);
        }
        if larger.is_empty() {
            return Ok(Value::block(rows, columns, values));
        }
        let tall = larger.iter().map(|(_, b)| b.rows).max().unwrap_or(1).max(rows);
        let broad = larger.iter().map(|(_, b)| b.columns).max().unwrap_or(1).max(columns);
        if tall as u64 * broad as u64 > 4_000_000 {
            return Err(Stop::Later);
        }
        let mut whole = Vec::with_capacity((tall * broad) as usize);
        for row in 0..tall {
            for column in 0..broad {
                let (r, c) = (if rows == 1 { 0 } else { row }, if columns == 1 { 0 } else { column });
                whole.push(if r >= rows || c >= columns {
                    Scalar::Failure(Failure::Missing)
                } else {
                    let at = (r * columns + c) as usize;
                    match larger.binary_search_by_key(&at, |(place, _)| *place) {
                        Ok(found) => crate::formula::pick(&larger[found].1, row, column),
                        Err(_) => values[at],
                    }
                });
            }
        }
        Ok(Value::block(tall, broad, whole))
    }
}
