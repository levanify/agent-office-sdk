use crate::engine::{Engine, Frame};
use crate::functions::Function;
use crate::inputs::Inputs;
use crate::maths::{exponent, logarithm, power};
use crate::scalar::{Failure, Found, Stop, Value};

#[derive(Clone, Copy)]
struct Annuity {
    rate: f64,
    periods: f64,
    present: f64,
    future: f64,
    at_start: f64,
}
pub fn or_number(n: f64) -> Found<f64> {
    if n.is_finite() { Ok(n) } else { Err(Stop::Fail(Failure::Number)) }
}
fn stretched(payment: f64, rate: f64, at_start: f64) -> f64 {
    if at_start == 0.0 { payment } else { payment * (1.0 + rate) }
}
fn growth_less_one(rate: f64, periods: f64) -> f64 {
    let base = 1.0 + rate;
    let grown = power(base, periods);
    let exact = (if base == 1.0 { rate } else { (logarithm(base) * rate) / (base - 1.0) }) * periods;
    if exact.abs() > 0.01 {
        return grown - 1.0;
    }
    let e = exponent(exact);
    if e == 1.0 { exact } else { ((e - 1.0) * exact) / logarithm(e) }
}
pub fn future_of(rate: f64, periods: f64, payment: f64, present: f64, at_start: f64) -> f64 {
    if rate == 0.0 {
        return -(present + payment * periods);
    }
    -(present * power(1.0 + rate, periods)
        + (stretched(payment, rate, at_start) * growth_less_one(rate, periods)) / rate)
}
fn cash_amount(left: f64, right: f64, calculate: impl Fn(f64, f64) -> f64) -> f64 {
    let result = calculate(left, right);
    if result.is_finite() {
        return result;
    }
    let scale = left.abs().max(right.abs());
    calculate(left / scale, right / scale) * scale
}
fn present_of(rate: f64, periods: f64, payment: f64, future: f64, at_start: f64) -> f64 {
    cash_amount(payment, future, |each, last| {
        if rate == 0.0 {
            -(last + each * periods)
        } else {
            (stretched(each, rate, at_start) * growth_less_one(rate, -periods)) / rate
                - last * power(1.0 + rate, -periods)
        }
    })
}
impl Annuity {
    fn payment(&self) -> f64 {
        let Annuity { rate, periods, at_start, .. } = *self;
        cash_amount(self.present, self.future, |first, last| {
            if rate == 0.0 {
                return -(first + last) / periods;
            }
            let each = if rate > 0.0 {
                ((first + last * power(1.0 + rate, -periods)) * rate) / growth_less_one(rate, -periods)
            } else {
                (-(first * power(1.0 + rate, periods) + last) * rate) / growth_less_one(rate, periods)
            };
            if at_start == 0.0 { each } else { each / (1.0 + rate) }
        })
    }
    fn interest_in(&self, period: f64) -> f64 {
        let Annuity { rate, periods, present, future, at_start } = *self;
        if at_start != 0.0 && period == 1.0 {
            return 0.0;
        }
        let payment = self.payment();
        let owed = (if rate > 0.0 {
            -present_of(rate, periods - period + 1.0, payment, future, at_start)
        } else {
            future_of(rate, period - 1.0, payment, present, at_start)
        }) * rate;
        if at_start == 0.0 { owed } else { owed / (1.0 + rate) }
    }
    fn principal_in(&self, period: f64) -> f64 {
        let Annuity { rate, periods, present, future, at_start } = *self;
        if rate == 0.0 || (at_start != 0.0 && period == 1.0) {
            return self.payment();
        }
        let before = period - if at_start == 0.0 { 1.0 } else { 2.0 };
        if rate > 0.0 {
            ((present + future) * rate * power(1.0 + rate, before - periods)) / growth_less_one(rate, -periods)
        } else {
            (-(present + future) * rate * power(1.0 + rate, before)) / growth_less_one(rate, periods)
        }
    }
    fn has(&self, period: f64) -> bool {
        self.rate > -1.0 && period >= 1.0 && period < self.periods + 1.0
    }
}

impl Engine {
    pub fn paid_evenly(&mut self, _: &Frame, function: Function, given: &Inputs) -> Found<Value> {
        let n = |at: usize| given.number(at, 0.0);
        let wrong = Err(Stop::Fail(Failure::Number));
        let found = match function {
            Function::Pmt => {
                let annuity = Annuity { rate: n(0), periods: n(1), present: n(2), future: n(3), at_start: n(4) };
                or_number(annuity.payment())
            }
            Function::Pv => or_number(present_of(n(0), n(1), n(2), n(3), n(4))),
            Function::Fv => or_number(future_of(n(0), n(1), n(2), n(3), n(4))),
            Function::Ipmt | Function::Ppmt => {
                let annuity = Annuity { rate: n(0), periods: n(2), present: n(3), future: n(4), at_start: n(5) };
                if !annuity.has(n(1)) {
                    wrong
                } else if function == Function::Ipmt {
                    or_number(annuity.interest_in(n(1)))
                } else {
                    or_number(annuity.principal_in(n(1)))
                }
            }
            Function::Nper => {
                let (rate, payment, present, future, at_start) = (n(0), n(1), n(2), n(3), n(4));
                if rate == 0.0 {
                    if payment == 0.0 { Err(Stop::Fail(Failure::Zero)) } else { Ok(-(present + future) / payment) }
                } else if rate <= -1.0 {
                    wrong
                } else {
                    let paid = payment * if at_start == 0.0 { 1.0 } else { 1.0 + rate };
                    let share = (paid - future * rate) / (present * rate + paid);
                    if share > 0.0 { or_number(logarithm(share) / logarithm(1.0 + rate)) } else { wrong }
                }
            }
            Function::CumulativeInterest | Function::CumulativePrincipal => {
                let (rate, periods, present, from, to, at_start) = (n(0), n(1), n(2), n(3), n(4), n(5));
                if rate <= 0.0
                    || periods <= 0.0
                    || present <= 0.0
                    || from < 1.0
                    || to < from
                    || to > periods
                    || (at_start != 0.0 && at_start != 1.0)
                {
                    return Err(Stop::Fail(Failure::Number));
                }
                let annuity = Annuity { rate, periods, present, future: 0.0, at_start };
                self.spend((to - from) as u32)?;
                let (mut sum, mut period) = (0.0, from.ceil());
                while period <= to {
                    sum += if function == Function::CumulativeInterest {
                        annuity.interest_in(period)
                    } else {
                        annuity.principal_in(period)
                    };
                    period += 1.0;
                }
                or_number(sum)
            }
            Function::Effect | Function::Nominal => {
                let (rate, times) = (n(0), n(1).trunc());
                if rate <= 0.0 || times < 1.0 {
                    wrong
                } else if function == Function::Effect {
                    or_number(power(1.0 + rate / times, times) - 1.0)
                } else {
                    or_number((power(1.0 + rate, 1.0 / times) - 1.0) * times)
                }
            }
            Function::Rri if n(0) <= 0.0 => wrong,
            Function::Rri => or_number(power(n(2) / n(1), 1.0 / n(0)) - 1.0),
            _ => {
                let (rate, present, future) = (n(0), n(1), n(2));
                if rate <= 0.0 || present <= 0.0 || future <= 0.0 {
                    wrong
                } else {
                    let growth = if rate < 1e-8 { rate * (1.0 - rate / 2.0) } else { logarithm(1.0 + rate) };
                    or_number((logarithm(future) - logarithm(present)) / growth)
                }
            }
        };
        found.map(Value::number)
    }
}
