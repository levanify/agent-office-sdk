use crate::engine::{Engine, Frame};
use crate::functions::Function;
use crate::inputs::Inputs;
use crate::maths::{exponent, logarithm, round_to};
use crate::scalar::{Block, Failure, Found, Scalar, Stop, Value};

struct Center {
    origin: f64,
    scale: f64,
    middle: f64,
}
fn center(numbers: &[f64]) -> Center {
    let mut origin = numbers.first().copied().unwrap_or(0.0);
    let mut scale = numbers.iter().fold(0.0f64, |most, n| most.max((n - origin).abs()));
    if scale == 0.0 {
        return Center { origin, scale: 1.0, middle: 0.0 };
    }
    if !scale.is_finite() {
        origin = 0.0;
        scale = numbers.iter().fold(0.0f64, |most, n| most.max(n.abs()));
    }
    let sum = numbers.iter().fold(0.0, |sum, n| sum + (n - origin) / scale);
    Center { origin, scale, middle: sum / numbers.len() as f64 }
}
fn spread(numbers: &[f64], is_sample: bool, is_variance: bool) -> Found<f64> {
    let count = numbers.len() as f64 - if is_sample { 1.0 } else { 0.0 };
    if count <= 0.0 {
        return Err(Stop::Fail(Failure::Zero));
    }
    let Center { origin, scale, middle } = center(numbers);
    let squares = numbers.iter().fold(0.0, |sum, n| {
        let distance = (n - origin) / scale - middle;
        sum + distance * distance
    });
    Ok(if is_variance { scale * (scale * (squares / count)) } else { scale * (squares / count).sqrt() })
}
fn mean(numbers: &[f64]) -> f64 {
    numbers.iter().fold(0.0, |sum, n| sum + n) / numbers.len() as f64
}
fn ascending(mut numbers: Vec<f64>) -> Vec<f64> {
    numbers.sort_by(|a, b| a.partial_cmp(b).unwrap_or(std::cmp::Ordering::Equal));
    numbers
}
fn percentile(sorted: &[f64], part: f64, is_exclusive: bool) -> Found<f64> {
    let wrong = Err(Stop::Fail(Failure::Number));
    if sorted.is_empty() || !(0.0..=1.0).contains(&part) {
        return wrong;
    }
    let count = sorted.len() as f64;
    let at = if is_exclusive { part * (count + 1.0) - 1.0 } else { part * (count - 1.0) };
    let below = at.floor();
    if below < 0.0 || below >= count {
        return wrong;
    }
    let low = sorted[below as usize];
    if at == below {
        return Ok(low);
    }
    let Some(&high) = sorted.get(below as usize + 1) else {
        return wrong;
    };
    let (fraction, span) = (at - below, high - low);
    Ok(if span.is_finite() { low + span * fraction } else { low * (1.0 - fraction) + high * fraction })
}
fn percent_rank(all: Vec<f64>, number: f64, digits: f64, function: Function) -> Found<f64> {
    let missing = Err(Stop::Fail(Failure::Missing));
    if digits < 1.0 {
        return Err(Stop::Fail(Failure::Number));
    }
    if all.is_empty() {
        return if function == Function::PercentRank { missing } else { Err(Stop::Fail(Failure::Number)) };
    }
    let is_exclusive = function == Function::PercentRankExclusive;
    let sorted = ascending(all);
    let Some(above) = sorted.iter().position(|&n| n >= number) else {
        return missing;
    };
    let high = sorted[above];
    if high > number && above == 0 {
        return missing;
    }
    if sorted.len() == 1 {
        return Ok(if is_exclusive { 0.5 } else { 1.0 });
    }
    let mut place = above as f64;
    if high > number {
        let low = sorted[above - 1];
        let span = high - low;
        let fraction = if span.is_finite() {
            (number - low) / span
        } else {
            (number / 2.0 - low / 2.0) / (high / 2.0 - low / 2.0)
        };
        place = place - 1.0 + fraction;
    }
    let count = sorted.len() as f64;
    let rank = if is_exclusive { (place + 1.0) / (count + 1.0) } else { place / (count - 1.0) };
    Ok(round_to(rank, digits, f64::floor))
}
fn paired(mut left: Vec<f64>, mut right: Vec<f64>, function: Function, at: f64) -> Found<f64> {
    let zero = Err(Stop::Fail(Failure::Zero));
    let count = left.len() as f64;
    if left.is_empty() {
        return if function == Function::Pearson { Err(Stop::Fail(Failure::Missing)) } else { zero };
    }
    let (x, y) = (center(&left), center(&right));
    let (mut xx, mut yy, mut xy) = (0.0, 0.0, 0.0);
    for (l, r) in left.iter_mut().zip(&mut right) {
        let a = (*l - x.origin) / x.scale - x.middle;
        let b = (*r - y.origin) / y.scale - y.middle;
        xx += a * a;
        yy += b * b;
        xy += a * b;
        (*l, *r) = (a, b);
    }
    if matches!(function, Function::Covariance | Function::SampleCovariance) {
        let divisor = if function == Function::Covariance { count } else { count - 1.0 };
        if divisor == 0.0 {
            return zero;
        }
        return Ok((xy / divisor * x.scale.max(y.scale)) * x.scale.min(y.scale));
    }
    if xx == 0.0 {
        return zero;
    }
    if matches!(function, Function::Correlation | Function::Pearson | Function::Determination) {
        if yy == 0.0 {
            return zero;
        }
        let correlation = xy / (xx * yy).sqrt();
        return Ok(if function == Function::Determination { correlation * correlation } else { correlation });
    }
    let slope = xy / xx;
    if function == Function::Slope {
        let change = slope * y.scale;
        return Ok(if change.is_finite() { change / x.scale } else { slope * (y.scale / x.scale) });
    }
    if function == Function::StandardError {
        if count < 3.0 {
            return zero;
        }
        let squared = left.iter().zip(&right).fold(0.0, |sum, (a, b)| {
            let residual = b - slope * a;
            sum + residual * residual
        });
        return Ok(y.scale * (squared / (count - 2.0)).sqrt());
    }
    let difference = at - x.origin;
    let position = if difference.is_finite() { difference / x.scale } else { at / x.scale - x.origin / x.scale };
    let prediction = y.middle + slope * (position - x.middle);
    let change = y.scale * prediction;
    Ok(if change.is_finite() { y.origin + change } else { y.scale * (y.origin / y.scale + prediction) })
}

impl Engine {
    pub fn numbers_in(&mut self, inputs: &[Value]) -> Found<Vec<f64>> {
        let mut found = Vec::new();
        self.each_number(inputs, |n| found.push(n))?;
        Ok(found)
    }
    fn numbers_with_words(&mut self, inputs: &[Value]) -> Found<Vec<f64>> {
        let mut found = Vec::new();
        for input in inputs {
            self.each_value(input, |engine, value, inside| {
                match value {
                    Scalar::Null if inside => {}
                    Scalar::Text(_) if inside => found.push(0.0),
                    other => found.push(engine.number(other)?),
                }
                Ok(())
            })?;
        }
        Ok(found)
    }
    pub fn sampled(&mut self, _: &Frame, function: Function, given: &Inputs) -> Found<Value> {
        let inputs: Vec<Value> = (0..given.0.len()).map(|at| given.value(at)).collect();
        let is_worded = matches!(
            function,
            Function::MaxA | Function::MinA | Function::AverageA | Function::DeviationA | Function::VarianceA
        ) || matches!(function, Function::PopulationDeviationA | Function::PopulationVarianceA);
        let all = if is_worded { self.numbers_with_words(&inputs)? } else { self.numbers_in(&inputs)? };
        let wrong = Err(Stop::Fail(Failure::Number));
        let found = match function {
            Function::Median => {
                let sorted = ascending(all);
                let half = sorted.len() / 2;
                if sorted.is_empty() {
                    wrong
                } else if sorted.len() % 2 == 1 {
                    Ok(sorted[half])
                } else {
                    let (low, high) = (sorted[half - 1], sorted[half]);
                    let sum = low + high;
                    Ok(if sum.is_finite() { sum / 2.0 } else { low / 2.0 + high / 2.0 })
                }
            }
            Function::Deviation | Function::DeviationA => spread(&all, true, false),
            Function::PopulationDeviation | Function::PopulationDeviationA => spread(&all, false, false),
            Function::Variance | Function::VarianceA => spread(&all, true, true),
            Function::PopulationVariance | Function::PopulationVarianceA => spread(&all, false, true),
            Function::SumOfSquares => Ok(all.iter().fold(0.0, |sum, n| sum + n * n)),
            Function::MaxA => Ok(all.into_iter().reduce(|a, b| if b > a { b } else { a }).unwrap_or(0.0)),
            Function::MinA => Ok(all.into_iter().reduce(|a, b| if b < a { b } else { a }).unwrap_or(0.0)),
            Function::AverageA if all.is_empty() => Err(Stop::Fail(Failure::Zero)),
            Function::AverageA => Ok(mean(&all)),
            Function::GeometricMean if all.is_empty() || all.iter().any(|&n| n <= 0.0) => wrong,
            Function::GeometricMean => Ok(exponent(mean(&all.into_iter().map(logarithm).collect::<Vec<f64>>()))),
            _ if all.is_empty() => Err(Stop::Fail(Failure::Missing)),
            _ if all.iter().any(|&n| n <= 0.0) => wrong,
            _ => Ok(1.0 / mean(&all.iter().map(|n| 1.0 / n).collect::<Vec<f64>>())),
        };
        found.map(Value::number)
    }
    pub fn ranked(&mut self, _: &Frame, function: Function, given: &Inputs) -> Found<Value> {
        let wrong = Err(Stop::Fail(Failure::Number));
        if matches!(function, Function::Rank | Function::RankAverage) {
            let among = given.value(1);
            if !matches!(among, Value::Range(_) | Value::One(Scalar::Failure(_))) {
                return Err(Stop::Fail(Failure::Value));
            }
            let all = self.numbers_in(&[among])?;
            let (number, is_largest) = (given.number(0, 0.0), given.number(2, 0.0) == 0.0);
            let equal = all.iter().filter(|&&n| n == number).count() as f64;
            let ahead = all.iter().filter(|&&n| if is_largest { n > number } else { n < number }).count() as f64;
            if equal == 0.0 {
                return Err(Stop::Fail(Failure::Missing));
            }
            return Ok(Value::number(ahead + if function == Function::Rank { 1.0 } else { (equal + 1.0) / 2.0 }));
        }
        let part = given.number(1, 0.0);
        if matches!(function, Function::Quartile | Function::QuartileExclusive) && (part < 0.0 || part.trunc() > 4.0) {
            return wrong.map(Value::number);
        }
        let all = self.numbers_in(&[given.value(0)])?;
        let found = match function {
            Function::Percentile => percentile(&ascending(all), part, false),
            Function::PercentileExclusive => percentile(&ascending(all), part, true),
            Function::Quartile => percentile(&ascending(all), part.trunc() / 4.0, false),
            Function::QuartileExclusive => percentile(&ascending(all), part.trunc() / 4.0, true),
            Function::Large | Function::Small => {
                let (place, count) = (part.ceil(), all.len() as f64);
                if place < 1.0 || place > count {
                    wrong
                } else {
                    let at = if function == Function::Large { count - place } else { place - 1.0 };
                    Ok(ascending(all)[at as usize])
                }
            }
            _ => percent_rank(all, part, given.number(2, 3.0), function),
        };
        found.map(Value::number)
    }
    pub fn related(&mut self, _: &Frame, function: Function, given: &Inputs) -> Found<Value> {
        let blocks = given.blocks_from(0);
        let (first, second) = (&blocks[0], &blocks[1]);
        let is_turned = matches!(
            function,
            Function::Slope
                | Function::Intercept
                | Function::Determination
                | Function::StandardError
                | Function::Forecast
        );
        let (xs, ys): (&Block, &Block) = if is_turned { (second, first) } else { (first, second) };
        for &value in xs.values.iter().chain(&ys.values) {
            if let Scalar::Failure(failure) = value {
                return Err(Stop::Fail(failure));
            }
        }
        if xs.values.len() != ys.values.len() {
            return Err(Stop::Fail(Failure::Missing));
        }
        let pairs = xs.values.iter().zip(&ys.values);
        let (left, right) = pairs
            .filter_map(|pair| if let (&Scalar::Number(x), &Scalar::Number(y)) = pair { Some((x, y)) } else { None })
            .unzip();
        paired(left, right, function, given.number(0, 0.0)).map(Value::number)
    }
}
