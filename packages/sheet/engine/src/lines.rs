use std::collections::HashMap;

use crate::engine::Engine;
use crate::judge::Judge;
use crate::program::By;
use crate::scalar::{Range, Scalar};
use crate::store::{DONE, STEP, UNSURE, scalar_of};

const SHORTEST: u32 = 64;

type Key = (u32, bool, u32);
#[derive(Default)]
pub struct Index {
    start: u32,
    end: u32,
    numbers: Vec<(f64, u32)>,
    readings: Vec<(f64, u32)>,
    texts: HashMap<u32, Vec<u32>>,
}
#[derive(Default)]
pub struct Lines {
    asked: HashMap<Key, u32>,
    known: HashMap<Key, Index>,
}
#[derive(Clone, Copy)]
struct Stretch {
    from: f64,
    to: f64,
    reading: Option<f64>,
}

impl Lines {
    pub fn clear(&mut self) {
        self.asked.clear();
        self.known.clear();
    }
}
fn between(sorted: &[(f64, u32)], from: f64, to: f64) -> &[(f64, u32)] {
    let start = sorted.partition_point(|(n, _)| *n < from);
    let end = sorted.partition_point(|(n, _)| *n <= to);
    if start < end { &sorted[start..end] } else { &[] }
}
fn stretch(judge: Judge) -> Option<Stretch> {
    let near = |n: f64| n.abs() * 4e-15;
    Some(match judge {
        Judge::Near(n) => Stretch { from: n - near(n), to: n + near(n), reading: Some(n) },
        Judge::Number(By::Less | By::AtMost, n) => Stretch { from: f64::NEG_INFINITY, to: n + near(n), reading: None },
        Judge::Number(By::More | By::AtLeast, n) => Stretch { from: n - near(n), to: f64::INFINITY, reading: None },
        _ => return None,
    })
}
fn key_of(range: &Range) -> Option<Key> {
    if range.columns() == 1 {
        Some((range.sheet, false, range.from_column))
    } else if range.rows() == 1 {
        Some((range.sheet, true, range.from_row))
    } else {
        None
    }
}
fn part(range: &Range, across: bool, from: u32, to: u32) -> Range {
    if across {
        Range { from_column: from, to_column: to, ..*range }
    } else {
        Range { from_row: from, to_row: to, ..*range }
    }
}

impl Index {
    fn stretched(&self, wanted: Stretch) -> [&[(f64, u32)]; 2] {
        let read = wanted.reading.map_or(&[] as &[_], |n| between(&self.readings, n, n));
        [between(&self.numbers, wanted.from, wanted.to), read]
    }
}
impl Engine {
    fn is_settled(&self, range: &Range) -> bool {
        let mut settled = true;
        self.store.each_filled(range, |_, marks, _| {
            settled = marks & STEP == DONE && marks & UNSURE == 0;
            settled
        });
        settled
    }
    fn index(&mut self, range: &Range) -> Option<(Key, u32, u32)> {
        let key = key_of(range)?;
        let (rows, columns) = self.store.extent(range);
        let length = rows.max(columns);
        if length < SHORTEST || rows == 0 || columns == 0 {
            return None;
        }
        let across = key.1;
        let from = if across { range.from_column } else { range.from_row };
        let last = from + length - 1;
        if !self.lines.known.contains_key(&key) {
            let asked = self.lines.asked.entry(key).or_default();
            *asked += 1;
            if *asked < 3 {
                return None;
            }
        }
        let mut index = self.lines.known.remove(&key).unwrap_or_default();
        if index.end == 0 || from < index.start {
            index = Index { start: from, end: from, ..Index::default() };
        }
        if index.end > last {
            self.lines.known.insert(key, index);
            return Some((key, from, last));
        }
        let rest = part(range, across, index.end, last);
        let settled = self.is_settled(&rest);
        let few = SHORTEST.max(((index.end - index.start) as f64).sqrt() as u32 * 2);
        if settled && (last + 1 - index.end > few || index.end == index.start) {
            self.lengthen(&mut index, &rest, across);
            index.end = last + 1;
        }
        self.lines.known.insert(key, index);
        settled.then_some((key, from, last))
    }
    fn lengthen(&mut self, index: &mut Index, rest: &Range, across: bool) {
        let mut filled = Vec::new();
        self.store.each_filled(rest, |id, marks, bits| {
            filled.push((id, scalar_of(marks, bits)));
            true
        });
        for (id, value) in filled {
            let (_, row, column) = self.store.place(id);
            let place = if across { column } else { row };
            match value {
                Scalar::Number(n) => index.numbers.push((n, place)),
                Scalar::Text(text) => {
                    if let Some(n) = self.words.number(text) {
                        index.readings.push((n, place));
                    }
                    let fold = self.words.fold(text);
                    index.texts.entry(fold).or_default().push(place);
                }
                _ => {}
            }
        }
        index.numbers.sort_by(|a, b| a.0.total_cmp(&b.0));
        index.readings.sort_by(|a, b| a.0.total_cmp(&b.0));
    }
    pub fn beside(&mut self, range: &Range, wanted: f64, how: i32) -> Option<Vec<u32>> {
        let (key, from, last) = self.index(range)?;
        let index = &self.lines.known[&key];
        let numbers = &index.numbers;
        let is_here = |&&(_, place): &&(f64, u32)| place >= from && place <= last;
        let nearest = if how < 0 {
            numbers[..numbers.partition_point(|(n, _)| *n < wanted)].iter().rev().find(is_here)
        } else {
            numbers[numbers.partition_point(|(n, _)| *n <= wanted)..].iter().find(is_here)
        };
        let mut places: Vec<u32> = nearest.map_or(Vec::new(), |&(n, _)| {
            let near = n.abs() * 4e-15;
            let (least, most) = if how < 0 { (n - near, n) } else { (n, n + near) };
            between(numbers, least, most).iter().filter(is_here).map(|(_, place)| place - from).collect()
        });
        places.sort_unstable();
        places.extend((index.end.max(from)..=last).map(|place| place - from));
        Some(places)
    }
    pub fn places(&mut self, range: &Range, judge: Judge) -> Option<Vec<u32>> {
        self.candidates(std::slice::from_ref(range), &[judge])
    }
    pub fn candidates(&mut self, ranges: &[Range], judges: &[Judge]) -> Option<Vec<u32>> {
        let mut found: Vec<((Key, u32, u32), Judge, Option<Stretch>)> = Vec::new();
        for (range, &judge) in ranges.iter().zip(judges) {
            let mut wanted = stretch(judge);
            if wanted.is_none() && !matches!(judge, Judge::Words { turned: false, .. }) {
                continue;
            }
            let Some(at) = self.index(range) else {
                continue;
            };
            for (known, _, theirs) in &mut found {
                if let (true, Some(theirs), Some(own)) = (*known == at, theirs, &mut wanted) {
                    if theirs.reading.is_none() && own.reading.is_none() {
                        own.from = own.from.max(theirs.from);
                        own.to = own.to.min(theirs.to);
                    }
                }
            }
            found.push((at, judge, wanted));
        }
        let mut best: Option<(usize, usize)> = None;
        for (i, (at, judge, wanted)) in found.iter().enumerate() {
            let index = &self.lines.known[&at.0];
            let count = match (wanted, judge) {
                (Some(wanted), _) => index.stretched(*wanted).iter().map(|part| part.len()).sum(),
                (None, Judge::Words { text, .. }) => {
                    let fold = self.words.fold(*text);
                    index.texts.get(&fold).map_or(0, Vec::len)
                }
                _ => continue,
            };
            if best.is_none_or(|(_, least)| count < least) {
                best = Some((i, count));
            }
        }
        let ((key, from, last), judge, wanted) = found[best?.0];
        let index = &self.lines.known[&key];
        let mut places: Vec<u32> = Vec::new();
        let mut take = |place: u32| {
            if place >= from && place <= last {
                places.push(place - from);
            }
        };
        if let Some(wanted) = wanted {
            index.stretched(wanted).iter().flat_map(|part| part.iter()).for_each(|(_, place)| take(*place));
        } else if let Judge::Words { text, .. } = judge {
            let fold = self.words.fold(text);
            index.texts.get(&fold).into_iter().flatten().for_each(|place| take(*place));
        }
        places.sort_unstable();
        places.extend((index.end.max(from)..=last).map(|place| place - from));
        Some(places)
    }
}
