use std::rc::Rc;

use crate::engine::{Engine, Frame};
use crate::formula::settled;
use crate::functions::Function;
use crate::inputs::Inputs;
use crate::scalar::{Block, Failure, Found, Lambda, Range, Scalar, Stop, Value};

const DEEPEST: u32 = 12;
const EACH_CALL: u32 = 128;
const LARGEST: f64 = 1_048_576.0;

fn cell_of(from: &Value, block: &Block, row: u32, column: u32) -> Value {
    match from {
        Value::Range(range) => Value::Range(Range::one(range.sheet, range.from_row + row, range.from_column + column)),
        _ => Value::One(block.at(row, column)),
    }
}
fn line_of(from: &Value, block: &Block, across: bool, line: u32) -> Value {
    match from {
        Value::Range(range) if across => {
            Value::Range(Range { from_row: range.from_row + line, to_row: range.from_row + line, ..*range })
        }
        Value::Range(range) => {
            Value::Range(Range { from_column: range.from_column + line, to_column: range.from_column + line, ..*range })
        }
        _ if across => Value::block(1, block.columns, (0..block.columns).map(|c| block.at(line, c)).collect()),
        _ => Value::block(block.rows, 1, (0..block.rows).map(|r| block.at(r, line)).collect()),
    }
}

impl Engine {
    pub fn apply(&mut self, frame: &Frame, lambda: &Lambda, inputs: Vec<Value>) -> Found<Value> {
        if inputs.len() < lambda.least || inputs.len() > lambda.slots.len() {
            return Ok(Value::failure(Failure::Value));
        }
        if self.depth >= DEEPEST {
            return Err(Stop::Later);
        }
        self.spend(EACH_CALL)?;
        let mut words = lambda.words.clone();
        let mut inputs = inputs.into_iter();
        for &slot in &lambda.slots {
            let slot = slot as usize;
            if words.len() <= slot {
                words.resize(slot + 1, None);
            }
            words[slot] = Some(inputs.next().unwrap_or(Value::LeftOut));
        }
        let own = Frame {
            sheet: frame.sheet,
            row: frame.row,
            column: frame.column,
            shape: frame.shape.clone(),
            words: words.into(),
            given: Default::default(),
        };
        self.depth += 1;
        let found = settled(self.eval(&own, lambda.body));
        self.depth -= 1;
        found
    }
    pub fn called(&mut self, frame: &Frame, what: Value, inputs: &[u32]) -> Found<Value> {
        match what {
            Value::Lambda(lambda) => {
                let mut given = Vec::with_capacity(inputs.len());
                for &input in inputs {
                    given.push(self.eval(frame, input)?);
                }
                self.apply(frame, &lambda, given)
            }
            Value::One(Scalar::Failure(_)) => Ok(what),
            _ => Ok(Value::failure(Failure::Reference)),
        }
    }
    fn only_one(&mut self, frame: &Frame, result: &Value) -> Found<Scalar> {
        let is_list = match result {
            Value::Block(block) => block.rows > 1 || block.columns > 1,
            Value::Range(range) => !range.single(),
            _ => false,
        };
        if is_list {
            return Ok(Scalar::Failure(Failure::CALCULATION));
        }
        Ok(match self.one(frame, result)? {
            Scalar::Null => Scalar::Number(0.0),
            other => other,
        })
    }
    pub fn mapped(&mut self, frame: &Frame, function: Function, given: &Inputs) -> Found<Value> {
        let mut waits = false;
        let found = match function {
            Function::Map => {
                let Some(run) = given.last_lambda() else {
                    return Err(Stop::Fail(Failure::Value));
                };
                let over = given.values_before_last();
                let mut blocks = Vec::with_capacity(over.len());
                for value in &over {
                    blocks.push(self.block(frame, value)?);
                }
                let rows = blocks.iter().map(|b| b.rows).max().unwrap_or(0);
                let columns = blocks.iter().map(|b| b.columns).max().unwrap_or(0);
                let mut values = Vec::with_capacity((rows * columns) as usize);
                for row in 0..rows {
                    for column in 0..columns {
                        let inputs = blocks.iter().zip(&over).map(|(block, from)| {
                            if row < block.rows && column < block.columns {
                                cell_of(from, block, row, column)
                            } else {
                                Value::failure(Failure::Missing)
                            }
                        });
                        let inputs = inputs.collect();
                        waits |= !self.gives_one(frame, &run, inputs, &mut values)?;
                    }
                }
                Ok(Value::block(rows, columns, values))
            }
            Function::ByRow | Function::ByColumn => {
                let (from, run) = (given.value(0), given.lambda(1));
                let block = self.block(frame, &from)?;
                let across = function == Function::ByRow;
                let count = if across { block.rows } else { block.columns };
                let mut values = Vec::with_capacity(count as usize);
                for line in 0..count {
                    waits |= !self.gives_one(frame, &run, vec![line_of(&from, &block, across, line)], &mut values)?;
                }
                Ok(if across { Value::block(count, 1, values) } else { Value::block(1, count, values) })
            }
            Function::Reduce | Function::Scan => self.folded(frame, function == Function::Scan, given),
            _ => {
                let (rows, columns) = (given.number(0, 0.0).trunc(), given.number(1, 0.0).trunc());
                if rows < 1.0 || columns < 1.0 || rows * columns > LARGEST {
                    return Err(Stop::Fail(Failure::Value));
                }
                let run = given.lambda(2);
                let mut values = Vec::with_capacity((rows * columns) as usize);
                for row in 1..=rows as u32 {
                    for column in 1..=columns as u32 {
                        let place = vec![Value::number(row as f64), Value::number(column as f64)];
                        waits |= !self.gives_one(frame, &run, place, &mut values)?;
                    }
                }
                Ok(Value::block(rows as u32, columns as u32, values))
            }
        };
        if waits { Err(Stop::Need) } else { found }
    }
    fn gives_one(&mut self, frame: &Frame, run: &Lambda, inputs: Vec<Value>, into: &mut Vec<Scalar>) -> Found<bool> {
        let found = match self.apply(frame, run, inputs) {
            Ok(found) => self.only_one(frame, &found),
            Err(stop) => Err(stop),
        };
        into.push(match found {
            Err(Stop::Need) => return Ok(false),
            found => found?,
        });
        Ok(true)
    }
    fn folded(&mut self, frame: &Frame, keeps_all: bool, given: &Inputs) -> Found<Value> {
        let (start, over, run) = (given.value(0), given.value(1), given.lambda(2));
        let block = self.block(frame, &over)?;
        let mut has_begun = !matches!(start, Value::LeftOut);
        let mut so_far = match start {
            Value::LeftOut => Value::One(Scalar::Null),
            start if keeps_all => Value::One(self.one(frame, &start)?),
            start => start,
        };
        let mut values = Vec::new();
        for row in 0..block.rows {
            for column in 0..block.columns {
                let next = cell_of(&over, &block, row, column);
                so_far = if has_begun {
                    let found = self.apply(frame, &run, vec![so_far, next])?;
                    if keeps_all { Value::One(self.only_one(frame, &found)?) } else { found }
                } else if keeps_all {
                    Value::One(block.at(row, column))
                } else {
                    next
                };
                has_begun = true;
                if keeps_all {
                    values.push(self.one(frame, &so_far)?);
                }
            }
        }
        Ok(if keeps_all { Value::block(block.rows, block.columns, values) } else { so_far })
    }
    pub fn lambda_here(&self, frame: &Frame, slots: &[u32], least: usize, body: u32) -> Value {
        Value::Lambda(Rc::new(Lambda { slots: slots.into(), least, body, words: frame.words.borrow().clone() }))
    }
}
