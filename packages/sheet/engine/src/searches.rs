use crate::engine::{Engine, Frame};
use crate::functions::Function;
use crate::lookups::Line;
use crate::scalar::{Failure, Found, Range, Scalar, Stop, Value};

fn sides(value: &Value) -> Option<(u32, u32)> {
    match value {
        Value::Range(range) => Some((range.rows(), range.columns())),
        Value::Block(block) => Some((block.rows, block.columns)),
        _ => None,
    }
}
fn failed(value: &Value) -> Found<()> {
    if let Value::One(Scalar::Failure(failure)) = value { Err(Stop::Fail(*failure)) } else { Ok(()) }
}

impl Engine {
    pub fn searched(&mut self, frame: &Frame, function: Function, inputs: &[u32], arrays: bool) -> Found<Value> {
        let is_match = function == Function::XMatch;
        let wanted = self.eval(frame, inputs[0])?;
        if arrays && wanted.many() {
            return Err(Stop::Later);
        }
        let wanted = self.one(frame, &wanted)?;
        let among = self.eval(frame, inputs[1])?;
        let results = if is_match { Value::LeftOut } else { self.eval(frame, inputs[2])? };
        let first = if is_match { 2 } else { 4 };
        let how = self.setting(frame, inputs.get(first), 0.0, arrays)?;
        let way = self.setting(frame, inputs.get(first + 1), 1.0, arrays)?;
        failed(&among)?;
        let Some((rows, columns)) = sides(&among) else { return Err(Stop::Later) };
        if rows > 1 && columns > 1 {
            return Err(Stop::Fail(Failure::Value));
        }
        failed(&results)?;
        let across = if is_match {
            rows == 1 && columns > 1
        } else {
            let Some((down, right)) = sides(&results) else { return Err(Stop::Later) };
            let across = rows == 1 && (columns > 1 || down != 1);
            if if across { right != columns } else { down != rows } {
                return Err(Stop::Fail(Failure::Value));
            }
            across
        };
        let line = self.line(&among, across, 0)?;
        let place = match self.search(&line, wanted, how, way) {
            Err(Stop::Fail(Failure::Missing)) if !is_match && wanted != Scalar::Failure(Failure::Missing) => {
                return match inputs.get(3).map(|&input| self.eval(frame, input)).transpose()? {
                    None | Some(Value::LeftOut) => Err(Stop::Fail(Failure::Missing)),
                    Some(other) => Ok(other),
                };
            }
            other => other?,
        };
        if is_match {
            return Ok(Value::number(place as f64 + 1.0));
        }
        match &results {
            Value::Range(range) if across => Ok(Value::Range(Range {
                from_column: range.from_column + place,
                to_column: range.from_column + place,
                ..*range
            })),
            Value::Range(range) => {
                Ok(Value::Range(Range { from_row: range.from_row + place, to_row: range.from_row + place, ..*range }))
            }
            Value::Block(block) if across && block.rows == 1 => Ok(Value::One(block.at(0, place))),
            Value::Block(block) if !across && block.columns == 1 => Ok(Value::One(block.at(place, 0))),
            _ => Err(Stop::Later),
        }
    }
    fn setting(&mut self, frame: &Frame, input: Option<&u32>, otherwise: f64, arrays: bool) -> Found<i32> {
        let Some(&input) = input else { return Ok(otherwise as i32) };
        let value = self.eval(frame, input)?;
        if arrays && value.many() {
            return Err(Stop::Later);
        }
        if let Value::LeftOut = value {
            return Ok(otherwise as i32);
        }
        let one = self.one(frame, &value)?;
        Ok(self.number(one)?.trunc() as i32)
    }
    fn search(&mut self, line: &Line, wanted: Scalar, how: i32, way: i32) -> Found<u32> {
        if let Scalar::Failure(failure) = wanted {
            return Err(Stop::Fail(failure));
        }
        if wanted == Scalar::Null || !(-1..=2).contains(&how) || way.abs() != 1 {
            return Err(Stop::Later);
        }
        if way == 1 && how != 1 && how != -1 {
            return self.same(line, wanted);
        }
        if how == 2 {
            return Err(Stop::Later);
        }
        let length = line.length();
        self.spend(length)?;
        let mut nearest: Option<(u32, Scalar)> = None;
        for next in 0..length {
            let place = if way < 0 { length - 1 - next } else { next };
            let value = line.at(self, place)?;
            if self.is_same(value, wanted) {
                return Ok(place);
            }
            let Some(gap) = self.gap(value, wanted) else { continue };
            if how == 0 || (gap < 0) != (how < 0) {
                continue;
            }
            let is_nearer = match nearest {
                None => true,
                Some((_, known)) => self.gap(value, known).unwrap_or(0) * how < 0,
            };
            if is_nearer {
                nearest = Some((place, value));
            }
        }
        match nearest {
            Some((place, _)) => Ok(place),
            None if how == 0 => Err(Stop::Fail(Failure::Missing)),
            None => Err(Stop::Later),
        }
    }
}
