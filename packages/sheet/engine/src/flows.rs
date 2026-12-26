use crate::annuity::{future_of, or_number};
use crate::dates::LAST;
use crate::engine::{Engine, Frame};
use crate::functions::Function;
use crate::inputs::Inputs;
use crate::maths::{exponent, largest, logarithm, power};
use crate::scalar::{Block, Failure, Found, Scalar, Stop, Value};

const CLOSE: f64 = 1e-7;
const NEGLIGIBLE: f64 = 1e-11;
const EXACT: f64 = 1e-13;
const NARROW: f64 = 1e-8;
const TRIES: usize = 200;
const FIRST_STEP: f64 = 0.001;
const HALVINGS: usize = 100;
const STEPS: usize = 50;
const NUDGE: f64 = 1e-6;
const FARTHEST: f64 = 12.0;
const APART: f64 = 0.02;

type Gap<'a> = &'a mut dyn FnMut(f64) -> f64;
type Balanced<'a> = &'a mut dyn FnMut(f64, f64) -> bool;

fn root_near(guess: f64, is_up: bool, gap: Gap, size: f64) -> Option<f64> {
    let (mut before, mut now) = (guess, guess + if is_up { FIRST_STEP } else { -FIRST_STEP });
    let (mut before_gap, mut now_gap) = (gap(before), gap(now));
    let arrived =
        |now: f64, before: f64, now_gap: f64, least: f64| (now - before).abs() <= CLOSE && now_gap.abs() <= least;
    for _ in 0..TRIES {
        if !now_gap.is_finite() {
            break;
        }
        if arrived(now, before, now_gap, CLOSE) {
            return Some(now);
        }
        if now_gap == before_gap {
            if arrived(now, before, now_gap, NEGLIGIBLE * size) {
                return Some(now);
            }
            now += if now > before { -FIRST_STEP } else { FIRST_STEP };
            now_gap = gap(now);
            if now_gap == before_gap {
                return None;
            }
        }
        let next = now - now_gap * (now - before) / (now_gap - before_gap);
        (before, before_gap) = (now, now_gap);
        now = next;
        now_gap = gap(now);
    }
    arrived(now, before, now_gap, CLOSE.max(NEGLIGIBLE * size)).then_some(now)
}
fn steepest(guess: f64, gap: Gap, balanced: Balanced) -> Option<f64> {
    let mut rate = guess;
    let mut now = gap(rate);
    for _ in 0..STEPS {
        if !now.is_finite() {
            break;
        }
        if balanced(rate, now) {
            return Some(rate);
        }
        let by = (1.0 + rate) * NUDGE;
        let slope = (gap(rate + by) - gap(rate - by)) / (2.0 * by);
        let next = largest(rate - now / slope, (rate - 1.0) / 2.0);
        if !next.is_finite() {
            return None;
        }
        rate = next;
        now = gap(rate);
    }
    None
}
fn nearest_rate(guess: f64, gap: Gap, balanced: Balanced) -> Option<f64> {
    let middle = logarithm(1.0 + guess);
    let mut at = |place: f64| gap(exponent(place) - 1.0);
    let positive = at(middle) > 0.0;
    let mut away = APART;
    while away < FARTHEST + middle.abs() {
        for side in [1.0, -1.0] {
            let (mut near, mut far) = (middle + side * (away - APART), middle + side * away);
            if far.abs() > FARTHEST {
                continue;
            }
            let residual = at(far);
            if !residual.is_finite() || (residual > 0.0) == positive {
                continue;
            }
            for _ in 0..HALVINGS {
                let half = near + (far - near) / 2.0;
                if (at(half) > 0.0) == positive { near = half } else { far = half }
            }
            let rate = exponent(far) - 1.0;
            if balanced(rate, at(far)) {
                return Some(rate);
            }
        }
        away += APART;
    }
    None
}
fn has_both_signs(amounts: &[f64]) -> bool {
    amounts.iter().any(|&n| n > 0.0) && amounts.iter().any(|&n| n < 0.0)
}
fn size_of(amounts: &[f64]) -> f64 {
    amounts.iter().fold(0.0, |sum, n| sum + n.abs())
}
fn scaled(amounts: &[f64]) -> Vec<f64> {
    let largest = amounts.iter().fold(0.0f64, |most, n| most.max(n.abs()));
    amounts.iter().map(|n| n / largest).collect()
}
fn worth_now(amounts: &[f64], rate: f64) -> f64 {
    let (mut growth, mut sum) = (1.0, 0.0);
    for amount in amounts {
        sum += amount / growth;
        growth *= 1.0 + rate;
    }
    sum
}
fn rate_of_return(given: &[f64], guess: f64, times: &mut u32) -> Option<f64> {
    if !has_both_signs(given) {
        return None;
    }
    let first = given.iter().position(|&n| n != 0.0)?;
    let last = given.iter().rposition(|&n| n != 0.0)?;
    let amounts = &given[first..=last];
    if let &[initial, end] = amounts {
        let rate = -end / initial - 1.0;
        return (rate.is_finite() && rate > -1.0).then_some(rate);
    }
    let size = size_of(amounts);
    if size.is_finite() {
        let mut gap = |rate: f64| {
            *times += 1;
            worth_now(amounts, rate)
        };
        for start in [guess, 0.1, -1.0 / 11.0, 2.0] {
            let is_up = !(gap(start) < 0.0);
            if let Some(found) = root_near(start, is_up, &mut gap, size)
                && found > CLOSE - 1.0
            {
                return Some(found);
            }
        }
    }
    let normal = scaled(amounts);
    let absolute: Vec<f64> = normal.iter().map(|n| n.abs()).collect();
    let magnitude = size_of(&normal);
    *times += 4 * STEPS as u32;
    steepest(guess, &mut |rate| worth_now(&normal, rate), &mut |rate, residual| {
        residual.abs() <= EXACT * magnitude && residual.abs() <= EXACT * worth_now(&absolute, rate)
    })
}
struct Dated {
    amounts: Vec<f64>,
    days: Vec<f64>,
}
impl Dated {
    fn worth(&self, rate: f64, is_net: bool) -> f64 {
        let first = self.days.first().copied().unwrap_or(0.0);
        self.amounts.iter().zip(&self.days).fold(0.0, |sum, (&amount, day)| {
            sum + if is_net { amount } else { amount.abs() } / power(1.0 + rate, (day - first) / 365.0)
        })
    }
    fn rate_of_return(mut self, guess: f64, times: &mut u32) -> Option<f64> {
        let start = self.amounts.iter().position(|&n| n != 0.0).unwrap_or(0);
        self.amounts.drain(..start);
        self.days.drain(..start);
        if !has_both_signs(&self.amounts) || guess <= -1.0 {
            return None;
        }
        let mut size = size_of(&self.amounts);
        if !size.is_finite() {
            self.amounts = scaled(&self.amounts);
            size = size_of(&self.amounts);
        }
        let first = self.amounts[0];
        let rest = self.amounts.iter().fold(0.0, |sum, n| sum + n) - first;
        let sign = if first > 0.0 { 1.0 } else { -1.0 };
        let mut gap = |rate: f64| {
            *times += 1;
            self.worth(rate, true) * sign
        };
        let mut balanced = |rate: f64, residual: f64| {
            residual.abs() <= size * EXACT && residual.abs() <= self.worth(rate, false) * EXACT
        };
        let at_guess = gap(guess);
        if balanced(guess, at_guess) {
            return Some(guess);
        }
        let mut rate = if guess == 0.0 { 1e-5 } else { guess };
        if first.abs() > rest.abs() && rate > 0.0 {
            rate = if rate < 1.0 { -rate } else { -0.5 };
        }
        let below = rate < 0.0;
        let (mut low, mut high, mut enclosed) = (if below { -1.0 } else { 0.0 }, 0.0, below);
        for _ in 0..=HALVINGS {
            let now = gap(rate);
            if enclosed && high - low < (1.0 + f64::abs(high + low)) * NARROW {
                let fits = if below { now.abs() < size * NARROW } else { gap(low) <= 0.0 && gap(high) >= 0.0 };
                if fits {
                    return Some(rate);
                }
            }
            if now < 0.0 {
                if !enclosed {
                    rate *= 2.0;
                    continue;
                }
                low = rate;
            } else {
                high = rate;
                enclosed = true;
            }
            rate = low + (high - low) / 2.0;
        }
        steepest(guess, &mut gap, &mut balanced).or_else(|| nearest_rate(guess, &mut gap, &mut balanced))
    }
}

impl Engine {
    fn dated(&mut self, values: &Block, dates: &Block, are_blanks_zero: bool) -> Found<Dated> {
        if self.date1904 {
            return Err(Stop::Instead);
        }
        let mut read = |block: &Block| -> Found<Vec<f64>> {
            let mut found = Vec::with_capacity(block.values.len());
            for &value in &block.values {
                if matches!(value, Scalar::Truth(_)) || (value == Scalar::Null && !are_blanks_zero) {
                    return Err(Stop::Fail(Failure::Value));
                }
                found.push(self.number(value)?);
            }
            Ok(found)
        };
        let amounts = read(values);
        let given = read(dates);
        let (amounts, given) = (amounts?, given?);
        let days: Vec<f64> = given.iter().map(|n| n.floor()).collect();
        let first = days.first().copied().unwrap_or(0.0);
        let least = if are_blanks_zero { 0.0 } else { 1.0 };
        if amounts.len() != days.len() || days.iter().any(|&day| day < first || day < least || day > LAST) {
            return Err(Stop::Fail(Failure::Number));
        }
        Ok(Dated { amounts, days })
    }
    pub fn returned(&mut self, _: &Frame, function: Function, given: &Inputs) -> Found<Value> {
        let wrong = Stop::Fail(Failure::Number);
        let found = match function {
            Function::Npv => {
                let rate = given.number(0, 0.0);
                let flows: Vec<Value> = (1..given.0.len()).map(|at| given.value(at)).collect();
                let mut all = vec![0.0];
                self.each_number(&flows, |n| all.push(n))?;
                let worth = if rate == -1.0 { f64::NAN } else { worth_now(&all, rate) };
                if worth.is_finite() { Ok(worth) } else { Err(Stop::Fail(Failure::Zero)) }
            }
            Function::Irr => {
                let flows = given.value(0);
                let guess = given.number(1, 0.1);
                let all = match self.numbers_in(std::slice::from_ref(&flows)) {
                    Err(Stop::Fail(_)) if matches!(flows, Value::Range(_)) => {
                        return Err(Stop::Fail(Failure::Value));
                    }
                    found => found?,
                };
                if guess <= -1.0 {
                    return Err(Stop::Fail(Failure::Value));
                }
                let mut times = 0;
                let found = rate_of_return(&all, guess, &mut times);
                self.spend(times.saturating_mul(all.len() as u32))?;
                found.ok_or(wrong)
            }
            Function::Mirr => {
                let all = self.numbers_in(&[given.value(0)])?;
                let (borrowing, investing) = (given.number(1, 0.0), given.number(2, 0.0));
                let last = all.len() as f64 - 1.0;
                let (mut paid, mut earned) = (0.0, 0.0);
                for (i, &flow) in all.iter().enumerate() {
                    if flow < 0.0 {
                        paid += flow / power(1.0 + borrowing, i as f64);
                    } else {
                        earned += flow * power(1.0 + investing, last - i as f64);
                    }
                }
                if all.len() < 2 || paid == 0.0 || investing == -1.0 || !f64::is_finite(paid) {
                    return Err(Stop::Fail(Failure::Zero));
                }
                or_number(power(-earned / paid, 1.0 / last) - 1.0)
            }
            Function::Rate => {
                let n = |at: usize| given.number(at, 0.0);
                let (periods, payment, present, future, at_start) = (n(0), n(1), n(2), n(3), n(4));
                let guess = given.number(5, 0.1);
                let mut owed = |rate: f64| future - future_of(rate, periods, payment, present, at_start);
                if guess <= -1.0 {
                    return Err(Stop::Fail(Failure::Value));
                }
                let is_up = !(owed(guess) > 0.0);
                let size = present.abs() + (payment * periods).abs() + future.abs();
                root_near(guess, is_up, &mut owed, size).filter(|&found| found > CLOSE - 1.0).ok_or(wrong)
            }
            Function::Xnpv => {
                let flows = self.dated(&given.block(1), &given.block(2), false)?;
                let rate = given.number(0, 0.0);
                if rate <= 0.0 { Err(wrong) } else { or_number(flows.worth(rate, true)) }
            }
            _ => {
                let (values, dates) = (given.block(0), given.block(1));
                let flows = self.dated(&values, &dates, true)?;
                if values.values.len() == 1 {
                    return Err(Stop::Fail(Failure::Missing));
                }
                let mut times = 0;
                let found = flows.rate_of_return(given.number(2, 0.1), &mut times);
                self.spend(times.saturating_mul(values.values.len() as u32))?;
                found.ok_or(wrong)
            }
        };
        found.map(Value::number)
    }
}
