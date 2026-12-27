use std::cmp::Ordering;
use std::collections::HashMap;
use std::rc::Rc;

use crate::engine::{Engine, Frame};
use crate::functions::Function;
use crate::inputs::Inputs;
use crate::program::{MOST_COLUMNS, MOST_ROWS};
use crate::scalar::{Block, Failure, Found, Range, Scalar, Stop, Value};

const MOST_CELLS: f64 = 4_000_000.0;
const LONGEST_LINE: u64 = 1_048_576;

fn fail<T>(failure: Failure) -> Found<T> {
    Err(Stop::Fail(failure))
}
fn or_zero(value: Scalar) -> Scalar {
    if value == Scalar::Null { Scalar::Number(0.0) } else { value }
}
fn made(rows: u32, columns: u32, at: impl Fn(u32, u32) -> Scalar) -> Found<Value> {
    if rows as f64 * columns as f64 > MOST_CELLS {
        return Err(Stop::Later);
    }
    let mut values = Vec::with_capacity((rows * columns) as usize);
    for row in 0..rows {
        for column in 0..columns {
            values.push(at(row, column));
        }
    }
    Ok(Value::block(rows, columns, values))
}
fn sides(value: &Value) -> Option<(u32, u32)> {
    match value {
        Value::Range(range) => Some((range.rows(), range.columns())),
        Value::Block(block) => Some((block.rows, block.columns)),
        _ => None,
    }
}
pub fn part(from: &Value, down: u32, right: u32, rows: u32, columns: u32) -> Found<Value> {
    match from {
        Value::Range(range) => Ok(Value::Range(Range {
            sheet: range.sheet,
            from_row: range.from_row + down,
            from_column: range.from_column + right,
            to_row: range.from_row + down + rows - 1,
            to_column: range.from_column + right + columns - 1,
        })),
        Value::Block(block) => made(rows, columns, |r, c| block.at(down + r, right + c)),
        _ => Err(Stop::Later),
    }
}
fn whole_count(n: f64) -> f64 {
    if n.trunc() == n { n } else { format!("{n:.14e}").parse().unwrap_or(n).trunc() }
}
fn kept(length: u32, wanted: Option<f64>) -> (u32, u32) {
    let count = wanted.map_or(length, |n| (length as f64).min(n.trunc().abs()) as u32);
    (if wanted.is_some_and(|n| n < 0.0) { length - count } else { 0 }, count)
}
fn left(length: u32, dropped: Option<f64>) -> (u32, u32) {
    let count = (length as f64).min(dropped.unwrap_or(0.0).trunc().abs()) as u32;
    (if dropped.is_some_and(|n| n < 0.0) { 0 } else { count }, length - count)
}
fn rows_of(from: &Block, rows: &[u32]) -> Found<Value> {
    made(rows.len() as u32, from.columns, |r, c| from.at(rows[r as usize], c))
}
fn columns_of(from: &Block, columns: &[u32]) -> Found<Value> {
    made(from.rows, columns.len() as u32, |r, c| from.at(r, columns[c as usize]))
}
fn rank(value: Scalar) -> i32 {
    match value {
        Scalar::Number(_) => 0,
        Scalar::Text(_) => 1,
        Scalar::Truth(_) => 2,
        _ => 3,
    }
}

impl Engine {
    fn order_of(&self, a: Scalar, b: Scalar, is_up: bool) -> Ordering {
        if a == Scalar::Null || b == Scalar::Null {
            return (a == Scalar::Null).cmp(&(b == Scalar::Null));
        }
        let found = rank(a).cmp(&rank(b)).then_with(|| match (a, b) {
            (Scalar::Text(a), Scalar::Text(b)) => self.words.compare(a, b).cmp(&0),
            (Scalar::Number(a), Scalar::Number(b)) => a.partial_cmp(&b).unwrap_or(Ordering::Equal),
            (Scalar::Truth(a), Scalar::Truth(b)) => a.cmp(&b),
            _ => Ordering::Equal,
        });
        if is_up { found } else { found.reverse() }
    }
    pub fn sorted(&self, count: u32, levels: &[(Vec<Scalar>, bool)]) -> Vec<u32> {
        let mut places: Vec<u32> = (0..count).collect();
        places.sort_by(|&a, &b| {
            levels
                .iter()
                .map(|(line, is_up)| self.order_of(line[a as usize], line[b as usize], *is_up))
                .find(|order| order.is_ne())
                .unwrap_or(Ordering::Equal)
        });
        places
    }
    fn wholes(&mut self, block: Option<Rc<Block>>) -> Found<Vec<f64>> {
        let Some(block) = block else {
            return Ok(vec![1.0]);
        };
        block.values.iter().map(|&value| self.number(value).map(f64::trunc)).collect()
    }
    fn sort(&mut self, given: &Inputs) -> Found<Value> {
        let from = given.block(0);
        let (by, orders) = (self.wholes(given.block_at(1))?, self.wholes(given.block_at(2))?);
        let across = given.truth(3, false);
        let wide = if across { from.rows } else { from.columns };
        if orders.len() != 1 && orders.len() != by.len() {
            return fail(Failure::Value);
        }
        let count = if across { from.columns } else { from.rows };
        let mut levels = Vec::with_capacity(by.len());
        for (i, &place) in by.iter().enumerate() {
            let order = orders[if orders.len() == 1 { 0 } else { i }];
            if place < 1.0 || place > wide as f64 || order.abs() != 1.0 {
                return fail(Failure::Value);
            }
            let at = place as u32 - 1;
            let line = (0..count).map(|i| if across { from.at(at, i) } else { from.at(i, at) }).collect();
            levels.push((line, order > 0.0));
        }
        let places = self.sorted(count, &levels);
        if across { columns_of(&from, &places) } else { rows_of(&from, &places) }
    }
    fn sort_by(&mut self, given: &Inputs) -> Found<Value> {
        let (from, by) = (given.block(0), given.blocks_from(1));
        let first = &by[0];
        let across = first.rows == 1 && first.columns == from.columns && from.columns > 1;
        let length = if across { from.columns } else { from.rows };
        let mut levels = Vec::new();
        for pair in by.chunks(2) {
            let way = match pair.get(1) {
                Some(order) => match order.at(0, 0) {
                    Scalar::Null => 1.0,
                    other => self.number(other)?,
                },
                None => 1.0,
            };
            let line = &pair[0];
            let is_fitting = if across {
                line.rows == 1 && line.columns == length
            } else {
                line.columns == 1 && line.rows == length
            };
            if !is_fitting || way.trunc().abs() != 1.0 {
                return fail(Failure::Value);
            }
            levels.push((line.values.clone(), way > 0.0));
        }
        let places = self.sorted(length, &levels);
        if across { columns_of(&from, &places) } else { rows_of(&from, &places) }
    }
    pub fn key_of(&self, value: Scalar) -> Found<(u8, u64)> {
        Ok(match value {
            Scalar::Text(id) if !self.words.at(id).is_ascii() => return Err(Stop::Later),
            Scalar::Text(id) => (9, self.words.fold(id) as u64),
            Scalar::Number(0.0) => Scalar::Number(0.0).pack(),
            value => value.pack(),
        })
    }
    fn unique(&mut self, given: &Inputs) -> Found<Value> {
        let (from, across, once) = (given.block(0), given.truth(1, false), given.truth(2, false));
        let (all, other) = if across { (from.columns, from.rows) } else { (from.rows, from.columns) };
        let mut seen: HashMap<Vec<(u8, u64)>, usize> = HashMap::new();
        let mut found: Vec<(u32, bool)> = Vec::new();
        for i in 0..all {
            let mut key = Vec::with_capacity(other as usize);
            for j in 0..other {
                key.push(self.key_of(if across { from.at(j, i) } else { from.at(i, j) })?);
            }
            let next = found.len();
            let at = *seen.entry(key).or_insert(next);
            if at == next { found.push((i, false)) } else { found[at].1 = true }
        }
        let chosen: Vec<u32> = found.iter().filter(|(_, more)| !once || !more).map(|(first, _)| *first).collect();
        if chosen.is_empty() {
            return fail(Failure::CALCULATION);
        }
        if across { columns_of(&from, &chosen) } else { rows_of(&from, &chosen) }
    }
    fn filter(&mut self, frame: &Frame, given: &Inputs) -> Found<Value> {
        let (from, include) = (given.block(0), given.block(1));
        let rows = include.rows == from.rows && include.columns == 1;
        if !rows && !(include.columns == from.columns && include.rows == 1) {
            return fail(Failure::Value);
        }
        let mut chosen = Vec::new();
        for (i, &value) in include.values.iter().enumerate() {
            if self.truth(value)? {
                chosen.push(i as u32);
            }
        }
        if !chosen.is_empty() {
            return if rows { rows_of(&from, &chosen) } else { columns_of(&from, &chosen) };
        }
        match given.later(2).map(|node| self.eval(frame, node)).transpose()? {
            None | Some(Value::LeftOut) => fail(Failure::CALCULATION),
            Some(other) => Ok(other),
        }
    }
    fn in_one_line(&mut self, given: &Inputs) -> Found<Vec<Scalar>> {
        let (from, how, by_column) = (given.block(0), given.number(1, 0.0).trunc(), given.truth(2, false));
        if !(0.0..=3.0).contains(&how) {
            return fail(Failure::Value);
        }
        let (blanks, errors) = (how == 1.0 || how == 3.0, how >= 2.0);
        if !blanks && from.values.len() as u64 > LONGEST_LINE {
            return fail(Failure::Number);
        }
        let mut found = Vec::new();
        let mut keep = |value: Scalar| {
            if !(blanks && value == Scalar::Null || errors && matches!(value, Scalar::Failure(_))) {
                found.push(value);
            }
        };
        if by_column {
            for column in 0..from.columns {
                (0..from.rows).for_each(|row| keep(from.at(row, column)));
            }
        } else {
            from.values.iter().for_each(|&value| keep(value));
        }
        if found.is_empty() { fail(Failure::CALCULATION) } else { Ok(found) }
    }
    fn chosen_lines(&mut self, given: &Inputs, is_rows: bool) -> Found<Value> {
        let from = given.block(0);
        let count = if is_rows { from.rows } else { from.columns };
        let mut places = Vec::new();
        for line in given.blocks_from(1) {
            if line.rows > 1 && line.columns > 1 {
                return fail(Failure::Value);
            }
            for &value in &line.values {
                let at = self.number(value)?.trunc();
                if at == 0.0 || at.abs() > count as f64 {
                    return fail(Failure::Value);
                }
                places.push(if at < 0.0 { (count as f64 + at) as u32 } else { at as u32 - 1 });
            }
        }
        if places.len() as i64 > if is_rows { MOST_ROWS } else { MOST_COLUMNS } {
            return fail(Failure::Number);
        }
        if is_rows {
            made(places.len() as u32, from.columns, |r, c| or_zero(from.at(places[r as usize], c)))
        } else {
            made(from.rows, places.len() as u32, |r, c| or_zero(from.at(r, places[c as usize])))
        }
    }
    fn wrapped(&mut self, given: &Inputs, is_rows: bool) -> Found<Value> {
        let (line, count) = (given.block(0), given.number(1, 0.0));
        let padding = given.one(2, Scalar::Failure(Failure::Missing));
        if line.rows > 1 && line.columns > 1 {
            return fail(Failure::Value);
        }
        if count < 1.0 {
            return fail(Failure::Number);
        }
        let length = line.values.len() as u32;
        let width = count.trunc().min(length as f64) as u32;
        let height = length.div_ceil(width);
        let (rows, columns) = if is_rows { (height, width) } else { (width, height) };
        if columns as i64 > MOST_COLUMNS || rows as i64 > MOST_ROWS {
            return fail(Failure::Number);
        }
        made(rows, columns, |r, c| {
            let at = if is_rows { r * columns + c } else { c * rows + r };
            line.values.get(at as usize).map_or(padding, |&value| or_zero(value))
        })
    }
    fn trimmed(&mut self, given: &Inputs) -> Found<Value> {
        let from = given.value(0);
        if let Value::One(Scalar::Failure(failure)) = from {
            return fail(failure);
        }
        let which = |at: usize| given.number(at, 3.0).trunc();
        let (down, across) = (which(1), which(2));
        if !(0.0..=3.0).contains(&down) || !(0.0..=3.0).contains(&across) {
            return fail(Failure::Value);
        }
        let Some((rows, columns)) = sides(&from) else {
            return Err(Stop::Later);
        };
        let mut filled = Vec::new();
        match &from {
            Value::Range(range) => {
                let mut ids = Vec::new();
                self.visit(range, |value, id| {
                    if value != Scalar::Null {
                        ids.push(id);
                    }
                    true
                })?;
                for id in ids {
                    let (_, row, column) = self.store.place(id);
                    filled.push((row - range.from_row, column - range.from_column));
                }
            }
            Value::Block(block) => {
                for row in 0..rows {
                    filled.extend((0..columns).filter(|&c| block.at(row, c) != Scalar::Null).map(|c| (row, c)));
                }
            }
            _ => {}
        }
        if filled.is_empty() {
            return fail(Failure::Reference);
        }
        let (mut top, mut bottom, mut start, mut end) = (rows, 0, columns, 0);
        for (row, column) in filled {
            (top, bottom) = (top.min(row), bottom.max(row));
            (start, end) = (start.min(column), end.max(column));
        }
        let top = if down % 2.0 == 1.0 { top } else { 0 };
        let bottom = if down > 1.0 { bottom } else { rows - 1 };
        let start = if across % 2.0 == 1.0 { start } else { 0 };
        let end = if across > 1.0 { end } else { columns - 1 };
        part(&from, top, start, bottom - top + 1, end - start + 1)
    }
    fn stacked(&mut self, given: &Inputs, is_down: bool) -> Found<Value> {
        let blocks = given.blocks_from(0);
        let missing = Scalar::Failure(Failure::Missing);
        if is_down {
            let columns = blocks.iter().map(|b| b.columns).max().unwrap_or(0);
            let rows: u64 = blocks.iter().map(|b| b.rows as u64).sum();
            if rows as f64 * columns as f64 > MOST_CELLS {
                return Err(Stop::Later);
            }
            let mut values = Vec::with_capacity(rows as usize * columns as usize);
            for block in &blocks {
                for row in 0..block.rows {
                    values.extend((0..columns).map(|c| if c < block.columns { block.at(row, c) } else { missing }));
                }
            }
            return Ok(Value::block(rows as u32, columns, values));
        }
        let rows = blocks.iter().map(|b| b.rows).max().unwrap_or(0);
        let owners: Vec<(&Rc<Block>, u32)> = blocks.iter().flat_map(|b| (0..b.columns).map(move |c| (b, c))).collect();
        made(rows, owners.len() as u32, |r, c| {
            let (block, column) = owners[c as usize];
            if r < block.rows { block.at(r, column) } else { missing }
        })
    }
    fn cut_short(&mut self, frame: &Frame, given: &Inputs, keeps: bool) -> Found<Value> {
        let from = match given.value(0) {
            Value::One(Scalar::Failure(failure)) => return fail(failure),
            other if sides(&other).is_some() => other,
            other => Value::Block(self.block(frame, &other)?),
        };
        let (rows, columns) = sides(&from).unwrap_or((1, 1));
        let side = if keeps { kept } else { left };
        let (down, right) = (side(rows, given.number_at(1)), side(columns, given.number_at(2)));
        if down.1 == 0 || right.1 == 0 {
            return fail(Failure::CALCULATION);
        }
        part(&from, down.0, right.0, down.1, right.1)
    }
    pub fn reshaped(&mut self, frame: &Frame, function: Function, given: &Inputs) -> Found<Value> {
        match function {
            Function::Sequence => {
                let (rows, columns) = (whole_count(given.number(0, 1.0)), whole_count(given.number(1, 1.0)));
                let (start, step) = (given.number(2, 1.0), given.number(3, 1.0));
                if rows < 0.0 || columns < 0.0 {
                    return fail(Failure::Value);
                }
                if rows == 0.0 || columns == 0.0 {
                    return fail(Failure::CALCULATION);
                }
                if rows * columns > MOST_CELLS {
                    return Err(Stop::Later);
                }
                self.spend((rows * columns) as u32)?;
                made(rows as u32, columns as u32, |r, c| {
                    Scalar::Number(start + (r as f64 * columns + c as f64) * step).finite()
                })
            }
            Function::Filter => self.filter(frame, given),
            Function::StackDown => self.stacked(given, true),
            Function::StackAcross => self.stacked(given, false),
            Function::Drop => self.cut_short(frame, given, false),
            Function::Take => self.cut_short(frame, given, true),
            Function::ToColumn => self.in_one_line(given).map(|all| Value::block(all.len() as u32, 1, all)),
            Function::ToRow => self.in_one_line(given).map(|all| Value::block(1, all.len() as u32, all)),
            Function::ChooseColumns => self.chosen_lines(given, false),
            Function::ChooseRows => self.chosen_lines(given, true),
            Function::Unique => self.unique(given),
            Function::Sort => self.sort(given),
            Function::SortBy => self.sort_by(given),
            Function::Transpose => {
                let from = given.block(0);
                made(from.columns, from.rows, |r, c| or_zero(from.at(c, r)))
            }
            Function::Expand => {
                let from = given.block(0);
                let rows = given.number(1, from.rows as f64).trunc();
                let columns = given.number(2, from.columns as f64).trunc();
                let padding = given.one(3, Scalar::Failure(Failure::Missing));
                if rows < from.rows as f64 || columns < from.columns as f64 {
                    return fail(Failure::Value);
                }
                if rows > MOST_ROWS as f64 || columns > MOST_COLUMNS as f64 {
                    return fail(Failure::Number);
                }
                made(rows as u32, columns as u32, |r, c| {
                    if r < from.rows && c < from.columns { or_zero(from.at(r, c)) } else { padding }
                })
            }
            Function::WrapRows => self.wrapped(given, true),
            Function::WrapColumns => self.wrapped(given, false),
            _ => self.trimmed(given),
        }
    }
}
