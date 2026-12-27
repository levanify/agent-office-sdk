use std::rc::Rc;

use crate::engine::{Engine, Frame};
use crate::functions::Function;
use crate::judge::{Judge, has_wildcard};
use crate::program::{By, MOST_COLUMNS, MOST_ROWS};
use crate::reshape::part;
use crate::scalar::{Block, Failure, Found, Range, Scalar, Stop, Value};

const STEPS_EACH: u32 = 5;

#[derive(Clone)]
pub enum Line {
    Range { range: Range, across: bool, length: u32 },
    Block { block: Rc<Block>, across: bool, line: u32, length: u32 },
}
impl Line {
    pub fn length(&self) -> u32 {
        match self {
            Line::Range { length, .. } | Line::Block { length, .. } => *length,
        }
    }
    pub fn at(&self, engine: &mut Engine, place: u32) -> Found<Scalar> {
        match self {
            Line::Range { range, across: true, .. } => engine.read(range, 0, place),
            Line::Range { range, .. } => engine.read(range, place, 0),
            Line::Block { block, across: true, line, .. } => Ok(block.at(*line, place)),
            Line::Block { block, line, .. } => Ok(block.at(place, *line)),
        }
    }
}
fn stretch_of(range: &Range, across: bool, from: u32, last: u32) -> Range {
    if across {
        Range { from_column: range.from_column + from, to_column: range.from_column + last, ..*range }
    } else {
        Range { from_row: range.from_row + from, to_row: range.from_row + last, ..*range }
    }
}
fn missing<T>() -> Found<T> {
    Err(Stop::Fail(Failure::Missing))
}

impl Engine {
    pub fn line(&self, table: &Value, across: bool, line: u32) -> Found<Line> {
        match table {
            Value::Range(range) => {
                let own = if across {
                    Range { from_row: range.from_row + line, to_row: range.from_row + line, ..*range }
                } else {
                    Range { from_column: range.from_column + line, to_column: range.from_column + line, ..*range }
                };
                let (rows, columns) = self.store.extent(range);
                Ok(Line::Range { range: own, across, length: if across { columns } else { rows } })
            }
            Value::Block(block) => Ok(Line::Block {
                block: block.clone(),
                across,
                line,
                length: if across { block.columns } else { block.rows },
            }),
            Value::One(Scalar::Failure(failure)) => Err(Stop::Fail(*failure)),
            _ => Err(Stop::Fail(Failure::Value)),
        }
    }
    pub fn same(&mut self, line: &Line, wanted: Scalar) -> Found<u32> {
        let target = match wanted {
            Scalar::Failure(failure) => return Err(Stop::Fail(failure)),
            Scalar::Null => Scalar::Number(0.0),
            Scalar::Text(id) if has_wildcard(self.words.at(id)) => return Err(Stop::Instead),
            other => other,
        };
        if let Line::Range { range, length, .. } = line {
            let judge = match target {
                Scalar::Number(n) => Some(Judge::Near(n)),
                Scalar::Text(text) => Some(Judge::Words { text, turned: false }),
                _ => None,
            };
            if let Some(places) = judge.and_then(|judge| self.places(range, judge)) {
                for place in places {
                    let value = line.at(self, place)?;
                    if place < *length && self.is_same(value, target) {
                        return Ok(place);
                    }
                }
                return missing();
            }
        }
        self.spend(line.length())?;
        for place in 0..line.length() {
            let value = line.at(self, place)?;
            if self.is_same(value, target) {
                return Ok(place);
            }
        }
        missing()
    }
    pub fn is_same(&mut self, value: Scalar, target: Scalar) -> bool {
        match (value, target) {
            (Scalar::Text(a), Scalar::Text(b)) => self.words.same(a, b),
            _ => self.gap(value, target) == Some(0),
        }
    }
    pub fn gap(&mut self, value: Scalar, target: Scalar) -> Option<i32> {
        match (value, target) {
            (Scalar::Number(_), Scalar::Number(_))
            | (Scalar::Text(_), Scalar::Text(_))
            | (Scalar::Truth(_), Scalar::Truth(_)) => Some(self.compare(value, target)),
            _ => None,
        }
    }
    fn next_filled(&self, line: &Line, from: u32, last: u32) -> u32 {
        let Line::Range { range, across, .. } = line else { return from };
        let mut found = None;
        self.store.each_filled(&stretch_of(range, *across, from, last), |id, _, _| {
            found = Some(id);
            false
        });
        found.map_or(last, |id| {
            let (_, row, column) = self.store.place(id);
            if *across { column - range.from_column } else { row - range.from_row }
        })
    }
    fn nearest(&mut self, line: &Line, wanted: Scalar, up: bool) -> Found<u32> {
        let target = match wanted {
            Scalar::Failure(failure) => return Err(Stop::Fail(failure)),
            Scalar::Null => Scalar::Number(0.0),
            other => other,
        };
        let mut best = None;
        if !up {
            for place in 0..line.length() {
                let value = line.at(self, place)?;
                match self.gap(value, target) {
                    None => continue,
                    Some(gap) if gap < 0 => break,
                    _ => best = Some(place),
                }
            }
            return best.map_or_else(missing, Ok);
        }
        let (mut low, mut high) = (0i64, line.length() as i64 - 1);
        while low <= high {
            let mut at = (low + high) >> 1;
            let middle = at;
            let value = line.at(self, at as u32)?;
            let mut gap = self.gap(value, target);
            while at < high && gap.is_none() {
                let next = self.next_filled(line, at as u32 + 1, high as u32);
                self.spend((next - at as u32).saturating_mul(STEPS_EACH))?;
                at = next as i64;
                let value = line.at(self, next)?;
                gap = self.gap(value, target);
            }
            match gap {
                Some(gap) if gap <= 0 => {
                    best = Some(at as u32);
                    if gap == 0 {
                        let mut last = at;
                        while last < high {
                            let value = line.at(self, last as u32 + 1)?;
                            if self.gap(value, target) != Some(0) {
                                break;
                            }
                            last += 1;
                        }
                        return Ok(last as u32);
                    }
                    low = at + 1;
                }
                _ => high = middle - 1,
            }
        }
        best.map_or_else(missing, Ok)
    }
    pub fn found(&mut self, frame: &Frame, function: Function, inputs: &[u32]) -> Found<Value> {
        let mut values = Vec::with_capacity(inputs.len());
        for (at, &input) in inputs.iter().enumerate() {
            let value = self.eval(frame, input)?;
            let is_table = at == usize::from(function != Function::Index);
            if is_table {
                values.push(value);
                continue;
            }
            values.push(Value::One(self.one(frame, &value)?));
        }
        let scalar = |engine: &mut Engine, at: usize, otherwise: f64| match values.get(at) {
            Some(Value::One(value)) => engine.number(*value),
            _ => Ok(otherwise),
        };
        if function == Function::Index {
            let (first, second, area) = (scalar(self, 1, 0.0)?, scalar(self, 2, -1.0)?, scalar(self, 3, 1.0)?);
            return self.at_index(frame, &values[0], first.trunc(), values.get(2).map(|_| second.trunc()), area);
        }
        let Value::One(wanted) = values[0] else {
            return Err(Stop::Later);
        };
        let table = values[1].clone();
        if function == Function::Match {
            let how = scalar(self, 2, 1.0)?;
            let (rows, columns) = match &table {
                Value::Range(range) => (range.rows(), range.columns()),
                Value::Block(block) => (block.rows, block.columns),
                Value::One(Scalar::Failure(failure)) => return Err(Stop::Fail(*failure)),
                _ => return missing(),
            };
            if rows > 1 && columns > 1 {
                return missing();
            }
            let line = self.line(&table, rows == 1 && columns > 1, 0)?;
            let place = if how == 0.0 { self.same(&line, wanted)? } else { self.nearest(&line, wanted, how > 0.0)? };
            return Ok(Value::number(place as f64 + 1.0));
        }
        let which = scalar(self, 2, 1.0)?;
        let nearest = match values.get(3) {
            Some(Value::One(value)) => self.truth(*value)?,
            _ => true,
        };
        let across = function == Function::HLookup;
        let first = self.line(&table, across, 0)?;
        let place = if nearest { self.nearest(&first, wanted, true)? } else { self.same(&first, wanted)? };
        if which < 1.0 {
            return Err(Stop::Fail(Failure::Value));
        }
        let sides = match &table {
            Value::Range(range) => (range.rows(), range.columns()),
            Value::Block(block) => (block.rows, block.columns),
            _ => return Err(Stop::Later),
        };
        if which.trunc() > if across { sides.0 } else { sides.1 } as f64 {
            return Err(Stop::Fail(Failure::Reference));
        }
        let line = self.line(&table, across, which.trunc() as u32 - 1)?;
        line.at(self, place).map(Value::One)
    }
    fn at_index(&mut self, frame: &Frame, from: &Value, first: f64, second: Option<f64>, area: f64) -> Found<Value> {
        let reference = || Err(Stop::Fail(Failure::Reference));
        if area.trunc() != 1.0 {
            return reference();
        }
        if let Value::One(Scalar::Failure(failure)) = from {
            return Err(Stop::Fail(*failure));
        }
        let (rows, columns, range) = match from {
            Value::Range(range) => (range.rows(), range.columns(), Some(*range)),
            other => {
                let block = self.block(frame, other)?;
                (block.rows, block.columns, None)
            }
        };
        if second.is_none() && range.is_some() && rows > 1 && columns > 1 {
            return reference();
        }
        let flat = second.is_none() && rows == 1;
        let row = if flat { 1.0 } else { first };
        let column = match second {
            _ if flat => first,
            None => f64::from(columns == 1),
            Some(second) => second,
        };
        if row < 0.0 || column < 0.0 {
            return Err(Stop::Fail(Failure::Value));
        }
        if row > rows as f64 || column > columns as f64 {
            return reference();
        }
        let (down, right) = ((row as u32).saturating_sub(1), (column as u32).saturating_sub(1));
        let tall = if row == 0.0 { rows } else { 1 };
        let wide = if column == 0.0 { columns } else { 1 };
        if let Some(range) = range {
            return Ok(Value::Range(Range {
                sheet: range.sheet,
                from_row: range.from_row + down,
                from_column: range.from_column + right,
                to_row: range.from_row + down + tall - 1,
                to_column: range.from_column + right + wide - 1,
            }));
        }
        if tall > 1 || wide > 1 {
            return part(from, down, right, tall, wide);
        }
        let block = self.block(frame, from)?;
        Ok(Value::One(block.at(down, right)))
    }
    pub fn where_fits(&mut self, frame: &Frame, function: Function, inputs: &[u32]) -> Found<Value> {
        let is_one = matches!(function, Function::SumIf | Function::AverageIf);
        let has_total = !is_one && !matches!(function, Function::CountIf | Function::CountIfs);
        let range_at = |at: usize| match function {
            Function::SumIf | Function::AverageIf => at != 1,
            _ => (at + usize::from(has_total)).is_multiple_of(2) || (has_total && at == 0),
        };
        let mut ranges = Vec::new();
        let mut judges = Vec::new();
        for (at, &input) in inputs.iter().enumerate() {
            let value = self.eval(frame, input)?;
            if range_at(at) {
                match value {
                    Value::Range(range) => ranges.push(range),
                    Value::One(Scalar::Failure(failure)) => return Err(Stop::Fail(failure)),
                    Value::LeftOut if is_one && at == 2 => {}
                    Value::Block(_) => return Err(Stop::Later),
                    _ => return Err(Stop::Fail(Failure::Value)),
                }
                continue;
            }
            let wanted = self.one(frame, &value)?;
            judges.push(self.judge(wanted)?);
        }
        let total = match function {
            _ if has_total => Some(ranges.remove(0)),
            _ if is_one => {
                let from = if ranges.len() > 1 { ranges.pop().unwrap_or(ranges[0]) } else { ranges[0] };
                let to_row = from.from_row + ranges[0].rows() - 1;
                let to_column = from.from_column + ranges[0].columns() - 1;
                if to_row as i64 > MOST_ROWS || to_column as i64 > MOST_COLUMNS {
                    return Err(Stop::Fail(Failure::Reference));
                }
                Some(Range { to_row, to_column, ..from })
            }
            _ => None,
        };
        let (rows, columns) = (ranges[0].rows(), ranges[0].columns());
        if ranges.iter().chain(total.iter()).any(|r| r.rows() != rows || r.columns() != columns) {
            return Err(Stop::Fail(Failure::Value));
        }
        let (mut sum, mut count) = (0.0, 0.0);
        let (is_most, is_least) = (function == Function::MaxIfs, function == Function::MinIfs);
        self.each_place(&ranges, &judges, total.as_ref(), |engine, down, right, times| {
            let Some(total) = &total else {
                count += times;
                return Ok(());
            };
            match engine.read(total, down, right)? {
                Scalar::Failure(failure) => return Err(Stop::Fail(failure)),
                Scalar::Number(n) if is_most || is_least => {
                    if count == 0.0 || (is_most && n > sum) || (is_least && n < sum) {
                        sum = n;
                    }
                    count = 1.0;
                }
                Scalar::Number(n) => {
                    sum += n;
                    count += 1.0;
                }
                _ => {}
            }
            Ok(())
        })?;
        Ok(Value::One(match function {
            Function::CountIf | Function::CountIfs => Scalar::Number(count),
            Function::AverageIf | Function::AverageIfs if count == 0.0 => Scalar::Failure(Failure::Zero),
            Function::AverageIf | Function::AverageIfs => Scalar::Number(sum / count),
            _ => Scalar::Number(sum),
        }))
    }
    fn each_place(
        &mut self,
        ranges: &[Range],
        judges: &[Judge],
        total: Option<&Range>,
        mut take: impl FnMut(&mut Engine, u32, u32, f64) -> Found<()>,
    ) -> Found<()> {
        let (rows, columns) = (ranges[0].rows(), ranges[0].columns());
        if let Some(places) = self.candidates(ranges, judges) {
            self.spend(places.len() as u32)?;
            for place in places {
                let (down, right) = if columns == 1 { (place, 0) } else { (0, place) };
                if self.all_fit(ranges, judges, down, right)? {
                    take(self, down, right, 1.0)?;
                }
            }
            return Ok(());
        }
        let (mut tall, mut wide) = (0, 0);
        for range in ranges {
            let (rows, columns) = self.store.extent(range);
            tall = tall.max(rows);
            wide = wide.max(columns);
            self.visit(range, |_, _| true)?;
        }
        let takes_blanks = judges.iter().all(|&judge| self.fits(judge, Scalar::Null));
        if let Some(total) = total
            && takes_blanks
        {
            let (rows, columns) = self.store.extent(total);
            (tall, wide) = (tall.max(rows), wide.max(columns));
        }
        self.spend(tall.saturating_mul(wide))?;
        for down in 0..tall {
            for right in 0..wide {
                if self.all_fit(ranges, judges, down, right)? {
                    take(self, down, right, 1.0)?;
                }
            }
        }
        let outside = rows as f64 * columns as f64 - tall as f64 * wide as f64;
        if outside > 0.0 && takes_blanks {
            if matches!(
                judges[0],
                Judge::Number(By::Unequal, _) | Judge::Words { turned: true, .. } | Judge::Blank | Judge::Empty
            ) {
                let (down, right) = if tall < rows { (tall, 0) } else { (0, wide) };
                take(self, down, right, outside)?;
            } else {
                return Err(Stop::Later);
            }
        }
        Ok(())
    }
    fn all_fit(&mut self, ranges: &[Range], judges: &[Judge], down: u32, right: u32) -> Found<bool> {
        for (range, &judge) in ranges.iter().zip(judges) {
            let value = self.read(range, down, right)?;
            if !self.fits(judge, value) {
                return Ok(false);
            }
        }
        Ok(true)
    }
}
