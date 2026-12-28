use std::rc::Rc;

use crate::engine::{Engine, Frame};
use crate::lent::Called;
use crate::maths::{apart, leftover, raised};
use crate::program::{By, MOST_COLUMNS, MOST_NESTED, MOST_ROWS, Node};
use crate::scalar::{Block, Failure, Found, Range, Scalar, Stop, Value};
use crate::steps::WORTH_KEEPING;
use crate::together::together;

const LONGEST: usize = 32_767;
const MOST_IN_BLOCK: u64 = 4_000_000;
const MOST_WITH_BLANKS: u64 = 65_536;

fn placed(offset: i32, own: u32, fixed: bool) -> i64 {
    offset as i64 + if fixed { 0 } else { own as i64 }
}
pub fn settled(found: Found<Value>) -> Found<Value> {
    match found {
        Err(Stop::Fail(failure)) => Ok(Value::failure(failure)),
        Ok(Value::One(scalar)) => Ok(Value::One(scalar.finite())),
        other => other,
    }
}

impl Engine {
    pub fn reference(&self, frame: &Frame, at: u32) -> Value {
        let its = &frame.shape.references[at as usize];
        let sheet = if its.sheet < 0 { frame.sheet } else { its.sheet as u32 };
        let from_row = placed(its.from_row, frame.row, its.fixed & 1 != 0);
        let from_column = placed(its.from_column, frame.column, its.fixed & 2 != 0);
        let to_row = placed(its.to_row, frame.row, its.fixed & 4 != 0);
        let to_column = placed(its.to_column, frame.column, its.fixed & 8 != 0);
        let (top, bottom) = (from_row.min(to_row), from_row.max(to_row));
        let (left, right) = (from_column.min(to_column), from_column.max(to_column));
        if top < 1 || left < 1 || bottom > MOST_ROWS || right > MOST_COLUMNS {
            return Value::failure(Failure::Reference);
        }
        Value::Range(Range {
            sheet,
            from_row: top as u32,
            from_column: left as u32,
            to_row: bottom as u32,
            to_column: right as u32,
        })
    }
    pub fn eval(&mut self, frame: &Frame, at: u32) -> Found<Value> {
        if self.nested == MOST_NESTED {
            return Err(Stop::Later);
        }
        self.nested += 1;
        let found = self.kept(frame, at);
        self.nested -= 1;
        found
    }
    fn kept(&mut self, frame: &Frame, at: u32) -> Found<Value> {
        let place = frame.given.borrow().iter().rposition(|(node, _)| *node == at);
        let Some(place) = place else {
            return self.evaluated(frame, at);
        };
        if let Some(known) = &frame.given.borrow()[place].1 {
            return Ok(known.clone());
        }
        let found = self.evaluated(frame, at)?;
        frame.given.borrow_mut()[place].1 = Some(found.clone());
        Ok(found)
    }
    fn evaluated(&mut self, frame: &Frame, at: u32) -> Found<Value> {
        let shape = frame.shape.clone();
        match &shape.nodes[at as usize] {
            Node::Value(value) => Ok(Value::One(*value)),
            Node::LeftOut => Ok(Value::LeftOut),
            Node::Reference(at) => Ok(self.reference(frame, *at)),
            Node::Array(block) => Ok(Value::Block(block.clone())),
            Node::Single(of) => {
                let value = self.eval(frame, *of)?;
                Ok(Value::One(self.one(frame, &value)?))
            }
            Node::Minus { of, arrays } => self.signed(frame, *of, *arrays, |n| 0.0 - n),
            Node::Percent { of, arrays } => self.signed(frame, *of, *arrays, |n| n / 100.0),
            Node::Operation { by, last, left, right, arrays } => {
                let (by, last) = (*by, *last);
                let a = self.eval(frame, *left)?;
                if !arrays {
                    let a = self.one(frame, &a)?;
                    let b = self.eval(frame, *right)?;
                    let b = self.one(frame, &b)?;
                    return self.operate(by, last, a, b).map(Value::One);
                }
                let b = self.eval(frame, *right)?;
                if !a.many() && !b.many() {
                    let (a, b) = (self.one(frame, &a)?, self.one(frame, &b)?);
                    return self.operate(by, last, a, b).map(Value::One);
                }
                let (a, b) = (self.block(frame, &a)?, self.block(frame, &b)?);
                let name = 2 + by as u32 * 2 + last as u32;
                let blocks = [a, b];
                let step = self.steps.step(name, &blocks);
                if let Some(known) = step.as_ref().and_then(|step| self.steps.known(step)) {
                    return Ok(Value::Block(known));
                }
                let [a, b] = &blocks;
                if let Some(values) = together(by, last, a, b) {
                    self.spend(values.len() as u32 / 4)?;
                    let (rows, columns) = (a.rows.max(b.rows), a.columns.max(b.columns));
                    let block = Rc::new(Block { rows, columns, values });
                    if let Some(step) = step {
                        self.steps.keep_step(step, &block);
                    }
                    return Ok(Value::Block(block));
                }
                self.spread(name, &blocks, |engine, values| engine.operate(by, last, values[0], values[1]))
            }
            Node::Call { function, inputs, arrays, twin } if function.repeats() => {
                let called = Called::Ours(*function, twin.as_deref());
                self.once(frame, at, |engine| settled(engine.call(frame, called, inputs, *arrays)))
            }
            Node::Call { function, inputs, arrays, twin } => {
                settled(self.call(frame, Called::Ours(*function, twin.as_deref()), inputs, *arrays))
            }
            Node::Lent { lent, inputs, arrays } => settled(self.call(frame, Called::Lent(lent), inputs, *arrays)),
            Node::Let { words, body } => {
                for (slot, value) in words {
                    let value = self.eval(frame, *value)?;
                    let mut known = frame.words.borrow_mut();
                    let slot = *slot as usize;
                    if known.len() <= slot {
                        known.resize(slot + 1, None);
                    }
                    known[slot] = Some(value);
                }
                self.eval(frame, *body)
            }
            Node::Lambda { slots, least, body } => Ok(self.lambda_here(frame, slots, *least, *body)),
            Node::Whole(of) => match self.eval(frame, *of)? {
                Value::Range(range) => self.whole_list(&range).map(Value::Range),
                Value::One(Scalar::Failure(failure)) => Ok(Value::failure(failure)),
                _ => Err(Stop::Later),
            },
            Node::Apply { what, inputs } => {
                let what = self.eval(frame, *what)?;
                self.called(frame, what, inputs)
            }
            Node::Again(number) => self.eval(frame, frame.shape.named[*number as usize]),
            Node::Word(slot) => frame.words.borrow().get(*slot as usize).cloned().flatten().ok_or(Stop::Later),
        }
    }
    fn signed(&mut self, frame: &Frame, of: u32, arrays: bool, change: fn(f64) -> f64) -> Found<Value> {
        let value = self.eval(frame, of)?;
        let work = |engine: &mut Engine, value: Scalar| -> Found<Scalar> {
            Ok(match engine.number(value) {
                Ok(n) => Scalar::Number(change(n)),
                Err(Stop::Fail(failure)) => Scalar::Failure(failure),
                Err(stop) => return Err(stop),
            })
        };
        if arrays && value.many() {
            let block = self.block(frame, &value)?;
            return self.spread(0, &[block], |engine, values| work(engine, values[0]));
        }
        let one = self.one(frame, &value)?;
        work(self, one).map(Value::One)
    }
    pub fn operate(&mut self, by: By, last: bool, left: Scalar, right: Scalar) -> Found<Scalar> {
        if let Scalar::Failure(_) = left {
            return Ok(left);
        }
        match by {
            By::Add | By::Subtract | By::Multiply | By::Divide | By::Power => {
                let a = match self.number(left) {
                    Err(Stop::Fail(failure)) => return Ok(Scalar::Failure(failure)),
                    other => other?,
                };
                let b = match self.number(right) {
                    Err(Stop::Fail(failure)) => return Ok(Scalar::Failure(failure)),
                    other => other?,
                };
                let result = match by {
                    By::Add => a + b,
                    By::Subtract => a - b,
                    By::Multiply => a * b,
                    By::Divide if b == 0.0 => return Ok(Scalar::Failure(Failure::Zero)),
                    By::Divide => a / b,
                    _ => match raised(a, b) {
                        Ok(n) => n,
                        Err(failure) => return Ok(Scalar::Failure(failure)),
                    },
                };
                if !result.is_finite() {
                    return Ok(Scalar::Failure(Failure::Number));
                }
                let tidy = last && matches!(by, By::Add | By::Subtract);
                Ok(Scalar::Number(if tidy { leftover(a, b, result) } else { result }))
            }
            By::Join => {
                if let Scalar::Failure(_) = right {
                    return Ok(right);
                }
                let mut text = self.text(left)?;
                text.push_str(&self.text(right)?);
                if text.len() > LONGEST {
                    return Err(Stop::Later);
                }
                self.written(&text)
            }
            By::Equal | By::Unequal => {
                if let Scalar::Failure(_) = right {
                    return Ok(right);
                }
                let same = match (left, right) {
                    (Scalar::Number(a), Scalar::Number(b)) => apart(a, b) == 0.0,
                    (Scalar::Text(a), Scalar::Text(b)) => self.words.compare(a, b) == 0,
                    _ => self.compare(left, right) == 0,
                };
                Ok(Scalar::Truth(same == (by == By::Equal)))
            }
            By::Less | By::More | By::AtMost | By::AtLeast => {
                if let Scalar::Failure(_) = right {
                    return Ok(right);
                }
                let order = match (left, right) {
                    (Scalar::Number(a), Scalar::Number(b)) => {
                        let gap = apart(a, b);
                        i32::from(gap > 0.0) - i32::from(gap < 0.0)
                    }
                    _ => self.compare(left, right),
                };
                Ok(Scalar::Truth(match by {
                    By::Less => order < 0,
                    By::More => order > 0,
                    By::AtMost => order <= 0,
                    _ => order >= 0,
                }))
            }
        }
    }
    pub fn compare(&mut self, left: Scalar, right: Scalar) -> i32 {
        let blank = |other: Scalar, words: &mut crate::words::Words| match other {
            Scalar::Text(_) => Scalar::Text(words.of("")),
            Scalar::Truth(_) => Scalar::Truth(false),
            _ => Scalar::Number(0.0),
        };
        let a = if left == Scalar::Null { blank(right, &mut self.words) } else { left };
        let b = if right == Scalar::Null { blank(left, &mut self.words) } else { right };
        let kind = |value: Scalar| match value {
            Scalar::Text(_) => 1,
            Scalar::Truth(_) => 2,
            _ => 0,
        };
        match (a, b) {
            (Scalar::Number(a), Scalar::Number(b)) => {
                let gap = leftover(a, b, a - b);
                if gap < 0.0 { -1 } else { i32::from(gap > 0.0) }
            }
            (Scalar::Text(a), Scalar::Text(b)) => self.words.compare(a, b),
            (Scalar::Truth(a), Scalar::Truth(b)) => a as i32 - b as i32,
            _ => kind(a) - kind(b),
        }
    }
    pub fn block(&mut self, frame: &Frame, value: &Value) -> Found<Rc<Block>> {
        match value {
            Value::Block(block) => Ok(block.clone()),
            Value::Range(range) if !range.single() => {
                let (rows, columns) = (range.rows(), range.columns());
                let size = rows as u64 * columns as u64;
                if size > MOST_IN_BLOCK || size > MOST_WITH_BLANKS && self.store.extent(range) != (rows, columns) {
                    return Err(Stop::Later);
                }
                if let Some(known) = self.steps.range(range) {
                    return Ok(known);
                }
                self.spend(rows * columns)?;
                self.saw_open = false;
                let mut values = vec![Scalar::Null; (rows * columns) as usize];
                let mut places = Vec::new();
                self.visit(range, |value, id| {
                    places.push((id, value));
                    true
                })?;
                for (id, value) in places {
                    let (_, row, column) = self.store.place(id);
                    values[((row - range.from_row) * columns + column - range.from_column) as usize] = value;
                }
                let block = Rc::new(Block { rows, columns, values });
                if !self.saw_open && block.values.len() >= WORTH_KEEPING {
                    self.steps.keep_range(*range, &block);
                }
                Ok(block)
            }
            other => {
                let one = self.one(frame, other)?;
                Ok(Rc::new(Block { rows: 1, columns: 1, values: vec![one] }))
            }
        }
    }
    pub fn spread(
        &mut self,
        name: u32,
        blocks: &[Rc<Block>],
        mut work: impl FnMut(&mut Engine, &[Scalar]) -> Found<Scalar>,
    ) -> Found<Value> {
        let rows = blocks.iter().map(|b| b.rows).max().unwrap_or(1);
        let columns = blocks.iter().map(|b| b.columns).max().unwrap_or(1);
        if rows as u64 * columns as u64 > MOST_IN_BLOCK {
            return Err(Stop::Later);
        }
        let step = if name == 0 { None } else { self.steps.step(name, blocks) };
        if let Some(known) = step.as_ref().and_then(|step| self.steps.known(step)) {
            return Ok(Value::Block(known));
        }
        self.spend((rows * columns).saturating_mul(2))?;
        let mut values = Vec::with_capacity((rows * columns) as usize);
        let mut picked = vec![Scalar::Null; blocks.len()];
        for row in 0..rows {
            for column in 0..columns {
                for (into, block) in picked.iter_mut().zip(blocks) {
                    *into = pick(block, row, column);
                }
                values.push(match work(self, &picked) {
                    Ok(value) => value.finite(),
                    Err(Stop::Fail(failure)) => Scalar::Failure(failure),
                    Err(stop) => return Err(stop),
                });
            }
        }
        let block = Rc::new(Block { rows, columns, values });
        if let Some(step) = step {
            self.steps.keep_step(step, &block);
        }
        Ok(Value::Block(block))
    }
}
pub fn pick(block: &Block, row: u32, column: u32) -> Scalar {
    let row = if block.rows == 1 { 0 } else { row };
    let column = if block.columns == 1 { 0 } else { column };
    if row < block.rows && column < block.columns { block.at(row, column) } else { Scalar::Failure(Failure::Missing) }
}
