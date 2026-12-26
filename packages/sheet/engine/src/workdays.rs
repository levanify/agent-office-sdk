use crate::dates::{Day, LAST};
use crate::engine::{Engine, Frame};
use crate::functions::Function;
use crate::scalar::{Failure, Found, Scalar, Stop, Value};

const EACH_WEEK: f64 = 5.0;

fn rests(serial: f64) -> bool {
    (serial as i64 - 2).rem_euclid(7) >= 5
}
fn holidays_from(holidays: &[f64], from: f64, to: f64) -> f64 {
    holidays.iter().filter(|&&day| day >= from && day <= to).count() as f64
}
fn count(holidays: &[f64], from: f64, to: f64) -> f64 {
    if from > to {
        return -count(holidays, to, from);
    }
    let weeks = ((to - from + 1.0) / 7.0).floor();
    let mut days = weeks * EACH_WEEK;
    let mut serial = from + weeks * 7.0;
    while serial <= to {
        days += f64::from(!rests(serial));
        serial += 1.0;
    }
    days - holidays_from(holidays, from, to)
}
fn after(holidays: &[f64], start: f64, days: f64) -> Option<f64> {
    let way = if days < 0.0 { -1.0 } else { 1.0 };
    let (mut at, mut left) = (start, days.abs());
    while left > 0.0 {
        let weeks = ((left - 1.0) / EACH_WEEK).floor();
        let to = at + way * 7.0 * weeks;
        if !(0.0..=LAST).contains(&to) {
            return None;
        }
        if weeks > 0.0 {
            left -= weeks * EACH_WEEK - holidays_from(holidays, (at + way).min(to), (at + way).max(to));
            at = to;
            continue;
        }
        at += way;
        if !(0.0..=LAST).contains(&at) {
            return None;
        }
        if !rests(at) && holidays_from(holidays, at, at) == 0.0 {
            left -= 1.0;
        }
    }
    Some(at)
}

impl Engine {
    pub fn workdays(&mut self, frame: &Frame, function: Function, inputs: &[u32], arrays: bool) -> Found<Value> {
        let mut n = [0.0; 2];
        for (into, &input) in n.iter_mut().zip(inputs) {
            let value = self.eval(frame, input)?;
            if value.many() {
                return Err(if arrays { Stop::Later } else { Stop::Fail(Failure::Value) });
            }
            let one = self.one(frame, &value)?;
            if let Scalar::Truth(_) = one {
                return Err(Stop::Fail(Failure::Value));
            }
            *into = self.number(one)?;
        }
        let given = match inputs.get(2) {
            Some(&input) => self.eval(frame, input)?,
            None => Value::LeftOut,
        };
        let from = self.day(n[0])?.serial;
        let to = if function == Function::NetworkDays { self.day(n[1])?.serial } else { 0.0 };
        let mut holidays: Vec<f64> = Vec::new();
        if !matches!(given, Value::LeftOut) {
            self.each_value(&given, |engine, value, _| {
                match value {
                    Scalar::Null => return Ok(()),
                    Scalar::Truth(_) => return Err(Stop::Fail(Failure::Value)),
                    _ => {}
                }
                let n = engine.number(value)?;
                let serial = engine.day(n)?.serial;
                if !rests(serial) && !holidays.contains(&serial) {
                    holidays.push(serial);
                }
                Ok(())
            })?;
        }
        if function == Function::NetworkDays {
            return Ok(Value::number(count(&holidays, from, to)));
        }
        after(&holidays, from, n[1].floor()).map(Value::number).ok_or(Stop::Fail(Failure::Number))
    }
    pub fn apart(&mut self, from: &Day, to: &Day, unit: Scalar) -> Found<Scalar> {
        let unit = self.text(unit)?;
        if from.serial > to.serial {
            return Err(Stop::Fail(Failure::Number));
        }
        let months = (to.year - from.year) * 12 + to.month - from.month - i64::from(to.day < from.day);
        Ok(Scalar::Number(match unit.to_ascii_lowercase().as_str() {
            "d" => to.serial - from.serial,
            "m" => months as f64,
            "y" => (months / 12) as f64,
            "ym" => (months % 12) as f64,
            _ => return Err(Stop::Later),
        }))
    }
}
