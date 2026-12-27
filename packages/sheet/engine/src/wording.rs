use std::rc::Rc;

use crate::dates::{Day, month_length, serial_for};
use crate::engine::{Engine, Frame};
use crate::formats;
use crate::functions::Function;
use crate::inputs::Inputs;
use crate::scalar::{Block, Failure, Found, Scalar, Stop, Value};
use crate::shown::{self, Shown};

const LONGEST: usize = 32_767;
const LONGEST_FORMAT: usize = 256;

fn fail<T>(failure: Failure) -> Found<T> {
    Err(Stop::Fail(failure))
}
#[derive(Clone, Copy)]
struct Cut {
    at: usize,
    length: usize,
}
fn cuts_in(text: &str, delimiters: &[String], any_case: bool) -> Found<Vec<Cut>> {
    let is_plain = text.is_ascii() && delimiters.iter().all(|d| d.is_ascii());
    if any_case && !is_plain {
        return Err(Stop::Instead);
    }
    let lowered = if any_case { text.to_ascii_lowercase() } else { text.to_owned() };
    let mut wanted: Vec<String> =
        delimiters.iter().map(|d| if any_case { d.to_ascii_lowercase() } else { d.clone() }).collect();
    wanted.retain(|d| !d.is_empty());
    wanted.sort();
    wanted.dedup();
    let mut cuts = Vec::new();
    let mut at = 0;
    while at < lowered.len() {
        let rest = &lowered[at..];
        let mut fitting = wanted.iter().filter(|d| rest.starts_with(d.as_str()));
        let first = fitting.next();
        if fitting.next().is_some() {
            return Err(Stop::Instead);
        }
        match first {
            Some(delimiter) => {
                cuts.push(Cut { at, length: delimiter.len() });
                at += delimiter.len();
            }
            None => at += rest.chars().next().map_or(1, char::len_utf8),
        }
    }
    Ok(cuts)
}
fn pieces<'a>(text: &'a str, delimiters: &Option<Vec<String>>, any_case: bool, skips: bool) -> Found<Vec<&'a str>> {
    let mut found = Vec::new();
    let mut from = 0;
    if let Some(delimiters) = delimiters {
        for cut in cuts_in(text, delimiters, any_case)? {
            found.push(&text[from..cut.at]);
            from = cut.at + cut.length;
        }
    }
    found.push(&text[from..]);
    if skips {
        found.retain(|piece| !piece.is_empty());
    }
    Ok(found)
}
fn days30(from: &Day, from_day: i64, to: &Day, to_day: i64) -> f64 {
    ((to.year - from.year) * 360 + (to.month - from.month) * 30 + to_day - from_day) as f64
}
fn is_last(day: &Day) -> bool {
    day.day == month_length(day.year, day.month)
}
fn is_long(year: i64) -> bool {
    month_length(year, 2) == 29
}
fn serial_on(year: i64, month: i64, day: f64) -> f64 {
    serial_for(year, month, day).unwrap_or(if year * 12 + month <= 1900 * 12 + 1 {
        -1.0
    } else {
        crate::dates::LAST + 1.0
    })
}
fn days_american(from: &Day, to: &Day) -> f64 {
    let ends = |day: &Day| day.month == 2 && is_last(day);
    let winter = ends(from);
    let start = if winter { 30 } else { from.day.min(30) };
    let is_thirty = winter && ends(to) || to.day == 31 && from.day >= 30;
    days30(from, start, to, if is_thirty { 30 } else { to.day })
}
fn average_year(from: &Day, to: &Day) -> f64 {
    let is_within = to.year == from.year
        || to.year == from.year + 1 && (from.month > to.month || from.month == to.month && from.day >= to.day);
    if !is_within {
        let days = serial_on(to.year + 1, 1, 1.0) - serial_on(from.year, 1, 1.0);
        return days / (to.year - from.year + 1) as f64;
    }
    let holds_leap_day = |year: i64| {
        let march = serial_on(year, 3, 1.0);
        is_long(year) && from.serial < march && to.serial >= march
    };
    let is_longer = if from.year == to.year {
        is_long(from.year)
    } else {
        holds_leap_day(from.year) || holds_leap_day(to.year) || to.month == 2 && to.day == 29
    };
    if is_longer { 366.0 } else { 365.0 }
}
fn year_fraction(one: &Day, other: &Day, basis: i64) -> f64 {
    let (from, to) = if one.serial <= other.serial { (one, other) } else { (other, one) };
    if from.serial == to.serial {
        return 0.0;
    }
    match basis {
        0 => days_american(from, to) / 360.0,
        1 => (to.serial - from.serial) / average_year(from, to),
        2 => (to.serial - from.serial) / 360.0,
        3 => (to.serial - from.serial) / 365.0,
        _ => days30(from, from.day.min(30), to, to.day.min(30)) / 360.0,
    }
}

impl Engine {
    fn delimiters(&mut self, frame: &Frame, given: &Value) -> Found<Vec<String>> {
        let block = self.block(frame, given)?;
        block.values.iter().map(|&value| self.text(value)).collect()
    }
    fn text_beside(&mut self, frame: &Frame, function: Function, given: &Inputs) -> Found<Value> {
        let text = given.text(0);
        let delimiters = self.delimiters(frame, &given.value(1))?;
        let which = given.number(2, 1.0).trunc();
        let (any_case, end_counts) = (given.truth(3, false), given.truth(4, false));
        if text.is_empty() {
            return self.worded_as("");
        }
        if which == 0.0 || which.abs() > text.encode_utf16().count() as f64 {
            return fail(Failure::Value);
        }
        let whole = Cut { at: text.len(), length: 0 };
        let start = Cut { at: 0, length: 0 };
        let cut = if delimiters.iter().any(|d| d.is_empty()) {
            Some(if which > 0.0 { start } else { whole })
        } else {
            let cuts = cuts_in(&text, &delimiters, any_case)?;
            let place = if which > 0.0 { which as i64 - 1 } else { cuts.len() as i64 + which as i64 };
            match usize::try_from(place).ok().and_then(|place| cuts.get(place)) {
                Some(&cut) => Some(cut),
                None if end_counts && which > 0.0 && place == cuts.len() as i64 => Some(whole),
                None if end_counts && which < 0.0 && place == -1 => Some(start),
                None => None,
            }
        };
        if let Some(cut) = cut {
            let is_before = function == Function::TextBefore;
            return self.worded_as(if is_before { &text[..cut.at] } else { &text[cut.at + cut.length..] });
        }
        match given.later(5).map(|node| self.eval(frame, node)).transpose()? {
            None | Some(Value::LeftOut) => fail(Failure::Missing),
            Some(other) => Ok(other),
        }
    }
    fn worded_as(&mut self, text: &str) -> Found<Value> {
        self.written(text).map(Value::One)
    }
    fn split(&mut self, frame: &Frame, given: &Inputs) -> Found<Value> {
        let text = given.text(0);
        let mut said = [None, None];
        for (at, into) in said.iter_mut().enumerate() {
            let Some(value) = given.value_at(at + 1) else {
                continue;
            };
            let delimiters = self.delimiters(frame, &value)?;
            if delimiters.iter().any(|d| d.is_empty()) {
                return fail(Failure::Value);
            }
            *into = Some(delimiters);
        }
        let [across, down] = said;
        if across.is_none() && down.is_none() {
            return fail(Failure::Value);
        }
        let (skips, any_case) = (given.truth(3, false), given.truth(4, false));
        let instead = given.one(5, Scalar::Failure(Failure::Missing));
        let mut rows = Vec::new();
        for line in pieces(&text, &down, any_case, skips)? {
            let mut row = Vec::new();
            for piece in pieces(line, &across, any_case, skips)? {
                row.push(Scalar::Text(self.words.of(piece)));
            }
            rows.push(row);
        }
        let columns = rows.iter().map(Vec::len).max().unwrap_or(0);
        if columns == 0 {
            return fail(Failure::CALCULATION);
        }
        let count = rows.len() as u32;
        let mut values = Vec::with_capacity(rows.len() * columns);
        for mut row in rows {
            row.resize(columns, instead);
            values.append(&mut row);
        }
        Ok(Value::block(count, columns as u32, values))
    }
    fn texts_in(&mut self, frame: &Frame, given: &Inputs, from: usize, keeps_blanks: bool) -> Found<Vec<String>> {
        let mut found = Vec::new();
        for at in from..given.0.len() {
            let block: Rc<Block> = self.block(frame, &given.value(at))?;
            for &value in &block.values {
                let text = self.text(value)?;
                if keeps_blanks || !text.is_empty() {
                    found.push(text);
                }
            }
        }
        Ok(found)
    }
    fn joined(&mut self, frame: &Frame, given: &Inputs) -> Found<Value> {
        let separators = self.delimiters(frame, &given.value(0))?;
        let texts = self.texts_in(frame, given, 2, !given.truth(1, true))?;
        let mut whole = String::new();
        for (at, text) in texts.iter().enumerate() {
            if at > 0 {
                whole.push_str(&separators[(at - 1) % separators.len()]);
            }
            whole.push_str(text);
            if whole.len() > LONGEST {
                return Err(Stop::Instead);
            }
        }
        self.worded_as(&whole)
    }
    fn formatted(&mut self, value: Scalar, code: &str) -> Found<Value> {
        let value = match value {
            Scalar::Text(id) => self.words.number(id).map_or(value, Scalar::Number),
            Scalar::Null => Scalar::Number(0.0),
            other => other,
        };
        let is_number = matches!(value, Scalar::Number(_));
        if code.is_empty() {
            let text = if is_number { String::new() } else { self.text(value)? };
            return self.worded_as(&text);
        }
        if code.len() > LONGEST_FORMAT {
            return Err(Stop::Instead);
        }
        let id = self.words.of(code);
        let known = self.formats.entry(id).or_insert_with(|| formats::read(code).map(Rc::new)).clone();
        let Some(format) = known else {
            return Err(Stop::Instead);
        };
        let text = match value {
            Scalar::Number(n) => match shown::number_as(n, &format, self.date1904) {
                Shown::Text(text) => text,
                Shown::Impossible => return fail(Failure::Value),
                Shown::Elsewhere => return Err(Stop::Instead),
            },
            Scalar::Truth(_) if format.sections.len() < 4 => self.text(value)?,
            other => shown::text_as(&self.text(other)?, &format),
        };
        if text.len() > LONGEST { Err(Stop::Instead) } else { self.worded_as(&text) }
    }
    pub fn phrased(&mut self, frame: &Frame, function: Function, given: &Inputs) -> Found<Value> {
        match function {
            Function::TextBefore | Function::TextAfter => self.text_beside(frame, function, given),
            Function::TextSplit => self.split(frame, given),
            Function::TextJoin => self.joined(frame, given),
            Function::Concat => {
                let whole = self.texts_in(frame, given, 0, false)?.concat();
                if whole.len() > LONGEST { Err(Stop::Instead) } else { self.worded_as(&whole) }
            }
            Function::Find => {
                let (wanted, text) = (given.text(0), given.text(1));
                if !text.is_ascii() || !wanted.is_ascii() {
                    return Err(Stop::Instead);
                }
                let start = given.number(2, 1.0).trunc() - 1.0;
                if start < 0.0 || start > text.len() as f64 {
                    return fail(Failure::Value);
                }
                let start = start as usize;
                match text[start..].find(&*wanted) {
                    Some(at) => Ok(Value::number((start + at + 1) as f64)),
                    None => fail(Failure::Value),
                }
            }
            Function::Text => self.formatted(given.one(0, Scalar::Null), &given.text(1)),
            Function::Search => {
                let (wanted, text) = (given.text(0), given.text(1));
                if !text.is_ascii() || !wanted.is_ascii() || wanted.contains(['*', '?', '~']) {
                    return Err(Stop::Instead);
                }
                let start = given.number(2, 1.0).trunc() - 1.0;
                if start < 0.0 || start >= text.len() as f64 {
                    return fail(Failure::Value);
                }
                let start = start as usize;
                match text[start..].to_ascii_lowercase().find(&wanted.to_ascii_lowercase()) {
                    Some(at) => Ok(Value::number((start + at + 1) as f64)),
                    None => fail(Failure::Value),
                }
            }
            Function::Proper => {
                let text = given.text(0);
                if !text.is_ascii() {
                    return Err(Stop::Instead);
                }
                let mut in_word = false;
                let made: String = text
                    .chars()
                    .map(|c| {
                        let was_in_word = in_word;
                        in_word = c.is_ascii_alphabetic();
                        if was_in_word { c.to_ascii_lowercase() } else { c.to_ascii_uppercase() }
                    })
                    .collect();
                self.worded_as(&made)
            }
            Function::Upper | Function::Lower => {
                let text = given.text(0);
                if !text.is_ascii() {
                    return Err(Stop::Instead);
                }
                let is_upper = function == Function::Upper;
                let made = if is_upper { text.to_ascii_uppercase() } else { text.to_ascii_lowercase() };
                self.worded_as(&made)
            }
            Function::Repeat => {
                let (text, times) = (given.text(0), given.number(1, 0.0));
                if !text.is_ascii() {
                    return Err(Stop::Instead);
                }
                if times < 0.0 || text.len() as f64 * times.trunc() > LONGEST as f64 {
                    return fail(Failure::Value);
                }
                let made = if text.is_empty() { String::new() } else { text.repeat(times.trunc() as usize) };
                self.worded_as(&made)
            }
            Function::Exact => Ok(Value::One(Scalar::Truth(given.text(0) == given.text(1)))),
            Function::YearFraction => {
                let (from, to) = (self.day(given.number(0, 0.0))?, self.day(given.number(1, 0.0))?);
                let basis = given.number(2, 0.0).trunc();
                if !(0.0..=4.0).contains(&basis) {
                    return fail(Failure::Number);
                }
                Ok(Value::number(year_fraction(&from, &to, basis as i64)))
            }
            Function::Days360 => {
                let (from, to) = (self.day(given.number(0, 0.0))?, self.day(given.number(1, 0.0))?);
                let found = if given.truth(2, false) {
                    days30(&from, from.day.min(30), &to, to.day.min(30))
                } else {
                    let start = if is_last(&from) { 30 } else { from.day };
                    days30(&from, start, &to, if to.day == 31 && start >= 30 { 30 } else { to.day })
                };
                Ok(Value::number(found))
            }
            Function::IsOmitted => Ok(Value::One(Scalar::Truth(matches!(given.value(0), Value::LeftOut)))),
            _ => Ok(Value::One(Scalar::Truth(matches!(given.one(0, Scalar::Null), Scalar::Truth(_))))),
        }
    }
}
