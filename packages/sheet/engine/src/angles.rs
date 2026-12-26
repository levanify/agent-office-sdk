use std::f64::consts::PI;

use crate::engine::{Engine, Frame};
use crate::functions::Function;
use crate::inputs::Inputs;
use crate::maths::{digits15, exponent, largest, logarithm, logarithm10, power, round_half, round_to, smallest};
use crate::scalar::{Failure, Found, Stop, Value};

fn unit_circle(radians: f64) -> Option<(f64, f64)> {
    let quarter = round_half(radians / (PI / 2.0));
    let x = if quarter == 0.0 {
        radians
    } else {
        let x = radians - quarter * 1.5707963267341256 - quarter * 6.077100506506192e-11;
        if radians.abs() > 1_000_000.0 || x.abs() <= 0.00001 {
            return None;
        }
        x
    };
    let squared = x * x;
    let (mut sine, mut cosine) = (1.0, 1.0);
    for n in (2..=20).rev().step_by(2) {
        let n = f64::from(n);
        sine = 1.0 - (squared * sine) / (n * (n + 1.0));
        cosine = 1.0 - (squared * cosine) / (n * (n - 1.0));
    }
    sine *= x;
    Some(match (quarter as i64).rem_euclid(4) {
        1 => (-sine, cosine),
        2 => (-cosine, -sine),
        3 => (sine, -cosine),
        _ => (cosine, sine),
    })
}
fn angle(x: f64, y: f64) -> f64 {
    let (a, b) = (x.abs(), y.abs());
    let slope = a.min(b) / a.max(b);
    let is_near = slope > 2f64.sqrt() - 1.0;
    let t = if is_near { (slope - 1.0) / (slope + 1.0) } else { slope };
    let mut series = 0.0;
    for odd in (1..=43).rev().step_by(2) {
        series = 1.0 / f64::from(odd) - t * t * series;
    }
    let acute = (if is_near { PI / 4.0 } else { 0.0 }) + t * series;
    let first = if a < b { PI / 2.0 - acute } else { acute };
    let upper = if x < 0.0 { PI - first } else { first };
    if y < 0.0 { -upper } else { upper }
}
fn steps_below(x: f64, step: f64) -> f64 {
    digits15(x / step).floor() * step
}
fn steps_above(x: f64, step: f64) -> f64 {
    digits15(x / step).ceil() * step
}
fn away_to_parity(x: f64, parity: f64) -> f64 {
    let whole = digits15(x.abs()).ceil();
    let found = if whole % 2.0 == parity { whole } else { whole + 1.0 };
    if x < 0.0 { -found } else { found }
}
fn hyperbolic(t: f64) -> (f64, f64, f64) {
    let decay = exponent(-t.abs());
    let ch = (1.0 + decay * decay) / 2.0;
    let sh = if t.abs() < 0.001 {
        t * (1.0 + t * t * (1.0 / 6.0 + t * t / 120.0)) * decay
    } else {
        t.signum() * (1.0 - decay * decay) / 2.0
    };
    (sh, ch, decay)
}
struct Asset {
    cost: f64,
    salvage: f64,
    life: f64,
}
impl Asset {
    fn decline_in(&self, period: f64, factor: f64) -> f64 {
        let rate = smallest(1.0, factor / self.life);
        let owned = self.cost * power(1.0 - rate, period - 1.0);
        largest(0.0, smallest(owned * rate, owned - self.salvage))
    }
    fn fastest(&self, time: f64, rate: f64) -> f64 {
        let (mut owned, mut written, mut age) = (self.cost, 0.0, 0.0);
        while age < time && owned > self.salvage {
            let left = owned - self.salvage;
            let straight = left / (self.life - age);
            let declining = smallest(left, owned * rate);
            if straight > declining {
                return written + straight * (time - age);
            }
            let part = declining * smallest(time - age, 1.0);
            if owned - part == owned {
                break;
            }
            written += part;
            owned -= part;
            age += 1.0;
        }
        written
    }
    fn declined(&self, time: f64, rate: f64) -> f64 {
        let whole = time.floor();
        let owned = self.cost * power(1.0 - rate, whole);
        self.cost - largest(self.salvage, owned)
            + largest(0.0, smallest(owned * rate, owned - self.salvage)) * (time - whole)
    }
    fn between(&self, from: f64, to: f64, factor: f64, only_declines: bool) -> f64 {
        let Asset { cost, salvage, life } = *self;
        let rate = smallest(1.0, factor / life);
        if from == to {
            return 0.0;
        }
        if cost < salvage {
            return if only_declines || from >= 1.0 { 0.0 } else { (cost - salvage) * smallest(to - from, 1.0) };
        }
        if only_declines {
            return self.declined(to, rate) - self.declined(from, rate);
        }
        let whole = from.floor();
        let owned = cost - self.fastest(whole, rate);
        let part = (from - whole) * largest(owned * rate, (owned - salvage) / (life - whole));
        Asset { cost: owned - part, salvage, life: life - from }.fastest(to - from, rate)
    }
}

impl Engine {
    pub fn figured(&mut self, _: &Frame, function: Function, given: &Inputs) -> Found<Value> {
        let x = given.number(0, 0.0);
        let by = given.number(1, 0.0);
        let wrong = Err(Stop::Fail(Failure::Number));
        let zero = Err(Stop::Fail(Failure::Zero));
        let found = match function {
            Function::Sin | Function::Cos | Function::Tan => {
                let (cosine, sine) = unit_circle(x).ok_or(Stop::Instead)?;
                Ok(match function {
                    Function::Sin => sine,
                    Function::Cos => cosine,
                    _ => sine / cosine,
                })
            }
            Function::Asin | Function::Acos if x.abs() > 1.0 => wrong,
            Function::Asin => Ok(angle(((1.0 - x) * (1.0 + x)).sqrt(), x)),
            Function::Acos => Ok(angle(x, ((1.0 - x) * (1.0 + x)).sqrt())),
            Function::Atan => Ok(angle(1.0, x)),
            Function::Atan2 if x == 0.0 && by == 0.0 => zero,
            Function::Atan2 => Ok(angle(x, by)),
            Function::Sinh | Function::Cosh | Function::Tanh => {
                let (sh, ch, decay) = hyperbolic(x);
                Ok(match function {
                    Function::Sinh => sh / decay,
                    Function::Cosh => ch / decay,
                    _ => sh / ch,
                })
            }
            Function::Radians => Ok(x * (PI / 180.0)),
            Function::Degrees => Ok(x * (180.0 / PI)),
            Function::Pi => Ok(PI),
            Function::Log10 if x <= 0.0 => wrong,
            Function::Log10 => Ok(logarithm10(x)),
            Function::Log => {
                let base = given.number(1, 10.0);
                if x <= 0.0 || base <= 0.0 {
                    wrong
                } else if base == 1.0 {
                    zero
                } else if base == 10.0 {
                    Ok(logarithm10(x))
                } else {
                    let found = logarithm(x) / logarithm(base);
                    let whole = round_half(found);
                    Ok(if power(base, whole) == x { whole } else { found })
                }
            }
            Function::Ceiling if x == 0.0 || by == 0.0 => Ok(0.0),
            Function::Floor if x == 0.0 => Ok(0.0),
            Function::Floor if by == 0.0 => zero,
            Function::Ceiling | Function::Floor if x > 0.0 && by < 0.0 => wrong,
            Function::Ceiling => Ok(steps_above(x, by)),
            Function::Floor => Ok(steps_below(x, by)),
            Function::CeilingMath | Function::FloorMath => {
                let (size, turns) = (given.number(1, 1.0).abs(), given.number(2, 0.0) != 0.0);
                if x == 0.0 || size == 0.0 {
                    Ok(0.0)
                } else if (function == Function::CeilingMath) != (x < 0.0 && turns) {
                    Ok(steps_above(x, size))
                } else {
                    Ok(steps_below(x, size))
                }
            }
            Function::ToMultiple if by == 0.0 || x == 0.0 => Ok(0.0),
            Function::ToMultiple if x * by < 0.0 => wrong,
            Function::ToMultiple => Ok(round_half(x / by) * by),
            Function::Quotient if by == 0.0 => zero,
            Function::Quotient => Ok((x / by).trunc()),
            Function::Even => Ok(away_to_parity(x, 0.0)),
            Function::Odd => Ok(away_to_parity(x, 1.0)),
            _ if x < 0.0 => wrong,
            _ => {
                let (mut product, mut factor) = (1.0, x.trunc());
                while factor > 1.0 {
                    product *= factor;
                    if !f64::is_finite(product) {
                        return Err(Stop::Fail(Failure::Number));
                    }
                    factor -= 1.0;
                }
                Ok(product)
            }
        };
        found.map(Value::number)
    }
    pub fn written_off(&mut self, _: &Frame, function: Function, given: &Inputs) -> Found<Value> {
        let n = |at: usize| given.number(at, 0.0);
        let (cost, salvage, life, period) = (n(0), n(1), n(2), n(3));
        let asset = Asset { cost, salvage, life };
        let wrong = Err(Stop::Fail(Failure::Number));
        let zero = Err(Stop::Fail(Failure::Zero));
        let found = match function {
            Function::StraightLine if life == 0.0 => zero,
            Function::StraightLine => Ok((cost - salvage) / life),
            Function::SumOfYears if salvage < 0.0 || life <= 0.0 || period <= 0.0 || period > life => wrong,
            Function::SumOfYears => Ok((cost - salvage) * (life - period + 1.0) * 2.0 / (life * (life + 1.0))),
            Function::DoubleDecline => {
                let factor = given.number(4, 2.0);
                let is_wrong = cost < 0.0 || salvage < 0.0 || life <= 0.0 || period <= 0.0;
                if is_wrong || period > life || factor <= 0.0 {
                    wrong
                } else {
                    Ok(asset.decline_in(period.max(1.0), factor))
                }
            }
            Function::FixedDecline => {
                let (in_first, years, year) = (given.number(4, 12.0).trunc(), life.trunc(), period.trunc());
                let last = years + if in_first < 12.0 { 1.0 } else { 0.0 };
                let is_wrong = cost < 0.0 || salvage < 0.0 || life <= 0.0 || period <= 0.0;
                if is_wrong || year > last || !(1.0..=12.0).contains(&in_first) {
                    wrong
                } else if cost == 0.0 {
                    Ok(0.0)
                } else {
                    let rate = round_to(1.0 - power(salvage / cost, 1.0 / life), 3.0, round_half);
                    let first = cost * rate * in_first / 12.0;
                    if year <= 1.0 {
                        Ok(first)
                    } else {
                        let part = (cost - first) * power(1.0 - rate, year - 2.0) * rate;
                        Ok(if year > years { part * (12.0 - in_first) / 12.0 } else { part })
                    }
                }
            }
            _ => {
                let (from, to, factor) = (period, n(4), given.number(5, 2.0));
                let is_wrong = cost < 0.0 || salvage < 0.0 || life < 0.0 || from < 0.0;
                if is_wrong || to > life || from > to || factor < 0.0 {
                    return Err(Stop::Fail(Failure::Number));
                }
                self.spend(to.min(life) as u32)?;
                if life == 0.0 { zero } else { Ok(asset.between(from, to, factor, given.truth(6, false))) }
            }
        };
        found.map(Value::number)
    }
}
