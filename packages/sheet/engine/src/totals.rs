use crate::engine::{Engine, Frame};
use crate::functions::Function;
use crate::scalar::{Failure, Found, Scalar, Stop, Value};

#[derive(Default)]
struct ScaledSum {
    total: f64,
    halvings: i32,
}
impl ScaledSum {
    fn add(&mut self, value: f64) {
        let term = if self.halvings == 0 { value } else { value / 2f64.powi(self.halvings) };
        let next = self.total + term;
        if next.is_finite() {
            self.total = next;
        } else {
            self.total = self.total / 2.0 + term / 2.0;
            self.halvings += 1;
        }
    }
    fn result(&self, divisor: f64) -> f64 {
        (self.total / divisor) * 2f64.powi(self.halvings)
    }
}

impl Engine {
    pub fn number(&mut self, value: Scalar) -> Found<f64> {
        match value {
            Scalar::Number(n) => Ok(n),
            Scalar::Null => Ok(0.0),
            Scalar::Truth(b) => Ok(f64::from(b)),
            Scalar::Text(id) => self.words.number(id).ok_or(Stop::Fail(Failure::Value)),
            Scalar::Failure(failure) => Err(Stop::Fail(failure)),
        }
    }
    pub fn truth(&mut self, value: Scalar) -> Found<bool> {
        match value {
            Scalar::Truth(b) => Ok(b),
            Scalar::Null => Ok(false),
            Scalar::Number(n) => Ok(n != 0.0),
            Scalar::Failure(failure) => Err(Stop::Fail(failure)),
            Scalar::Text(id) => {
                let text = self.words.at(id);
                if text.eq_ignore_ascii_case("true") {
                    Ok(true)
                } else if text.eq_ignore_ascii_case("false") {
                    Ok(false)
                } else {
                    Err(Stop::Fail(Failure::Value))
                }
            }
        }
    }
    pub fn text(&mut self, value: Scalar) -> Found<String> {
        Ok(match value {
            Scalar::Text(id) => self.words.at(id).to_owned(),
            Scalar::Null => String::new(),
            Scalar::Truth(b) => if b { "TRUE" } else { "FALSE" }.to_owned(),
            Scalar::Number(n) => {
                let id = self.words.of_number(n);
                self.words.at(id).to_owned()
            }
            Scalar::Failure(failure) => return Err(Stop::Fail(failure)),
        })
    }
    pub fn each_value(
        &mut self,
        input: &Value,
        mut take: impl FnMut(&mut Engine, Scalar, bool) -> Found<()>,
    ) -> Found<()> {
        match input {
            Value::One(value) => take(self, *value, false),
            Value::LeftOut => take(self, Scalar::Number(0.0), false),
            Value::Lambda(_) => take(self, Scalar::Failure(Failure::CALCULATION), false),
            Value::Block(block) => {
                for &value in &block.values {
                    take(self, value, true)?;
                }
                Ok(())
            }
            Value::Range(range) => {
                let mut values = std::mem::take(&mut self.spare);
                values.clear();
                let seen = self.visit(range, |value, _| {
                    values.push(value);
                    true
                });
                let mut found = seen;
                if found.is_ok() {
                    for &value in &values {
                        found = take(self, value, true);
                        if found.is_err() {
                            break;
                        }
                    }
                }
                self.spare = values;
                found
            }
        }
    }
    pub fn each_number(&mut self, inputs: &[Value], mut take: impl FnMut(f64)) -> Found<()> {
        for input in inputs {
            if let Value::Range(range) = input {
                let mut wrong = None;
                self.visit(range, |value, _| {
                    match value {
                        Scalar::Number(n) => take(n),
                        Scalar::Failure(failure) => wrong = Some(failure),
                        _ => {}
                    }
                    wrong.is_none()
                })?;
                if let Some(failure) = wrong {
                    return Err(Stop::Fail(failure));
                }
                continue;
            }
            self.each_value(input, |engine, value, inside| {
                match value {
                    Scalar::Number(n) => take(n),
                    Scalar::Failure(failure) => return Err(Stop::Fail(failure)),
                    _ if inside => {}
                    other => take(engine.number(other)?),
                }
                Ok(())
            })?;
        }
        Ok(())
    }
    pub fn total(&mut self, frame: &Frame, function: Function, inputs: &[Value]) -> Found<Scalar> {
        let mut count = 0u64;
        Ok(match function {
            Function::Sum | Function::Average => {
                let mut sum = ScaledSum::default();
                self.each_number(inputs, |n| {
                    sum.add(n);
                    count += 1;
                })?;
                if function == Function::Sum {
                    Scalar::Number(sum.result(1.0))
                } else if count == 0 {
                    Scalar::Failure(Failure::Zero)
                } else {
                    Scalar::Number(sum.result(count as f64))
                }
            }
            Function::Max | Function::Min => {
                let mut best: Option<f64> = None;
                let is_max = function == Function::Max;
                self.each_number(inputs, |n| {
                    if best.is_none_or(|b| if is_max { n > b } else { n < b }) {
                        best = Some(n);
                    }
                })?;
                Scalar::Number(best.unwrap_or(0.0))
            }
            Function::Product => {
                let mut product = 1.0;
                self.each_number(inputs, |n| {
                    product *= n;
                    count += 1;
                })?;
                Scalar::Number(if count == 0 { 0.0 } else { product })
            }
            Function::Count => {
                for input in inputs {
                    self.each_value(input, |engine, value, inside| {
                        let counts = matches!(value, Scalar::Number(_))
                            || (!inside && !matches!(engine.number(value), Err(Stop::Fail(_))));
                        count += u64::from(counts);
                        Ok(())
                    })?;
                }
                Scalar::Number(count as f64)
            }
            Function::CountA => {
                for input in inputs {
                    self.each_value(input, |_, value, inside| {
                        count += u64::from(!inside || value != Scalar::Null);
                        Ok(())
                    })?;
                }
                Scalar::Number(count as f64)
            }
            Function::And | Function::Or => {
                let (mut yes, mut no) = (0u64, 0u64);
                let strict = self.legacy_text;
                for input in inputs {
                    self.each_value(input, |engine, value, inside| {
                        if inside && matches!(value, Scalar::Null | Scalar::Text(_)) {
                            return Ok(());
                        }
                        match engine.truth(value) {
                            Ok(true) => yes += 1,
                            Ok(false) => no += 1,
                            Err(Stop::Fail(_)) if matches!(value, Scalar::Text(_)) && !strict => {}
                            Err(stop) => return Err(stop),
                        }
                        Ok(())
                    })?;
                }
                if yes + no == 0 {
                    Scalar::Failure(Failure::Value)
                } else {
                    Scalar::Truth(if function == Function::And { no == 0 } else { yes > 0 })
                }
            }
            Function::SumProduct => self.sum_of_products(frame, inputs)?,
            _ => return Err(Stop::Later),
        })
    }
    fn sum_of_products(&mut self, frame: &Frame, inputs: &[Value]) -> Found<Scalar> {
        let mut blocks = Vec::with_capacity(inputs.len());
        for input in inputs {
            blocks.push(self.block(frame, input)?);
        }
        let (rows, columns) = (blocks[0].rows, blocks[0].columns);
        if blocks.iter().any(|b| b.rows != rows || b.columns != columns) {
            return Err(Stop::Fail(Failure::Value));
        }
        let alone = rows == 1 && columns == 1;
        let mut total = 0.0;
        for at in 0..(rows * columns) as usize {
            let mut product = 1.0;
            for block in &blocks {
                match block.values[at] {
                    Scalar::Failure(failure) => return Err(Stop::Fail(failure)),
                    Scalar::Text(_) if alone => return Err(Stop::Fail(Failure::Value)),
                    Scalar::Number(n) => product *= n,
                    _ => product *= 0.0,
                }
            }
            total += product;
        }
        Ok(Scalar::Number(total))
    }
}
