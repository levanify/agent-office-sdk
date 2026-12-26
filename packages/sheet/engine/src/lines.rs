use std::collections::HashMap;
use std::rc::Rc;

use crate::engine::Engine;
use crate::judge::Judge;
use crate::program::By;
use crate::scalar::{Range, Scalar};
use crate::store::{DONE, STEP};

const SHORTEST: u32 = 64;

#[derive(Default)]
pub struct Index {
    numbers: Vec<(f64, u32)>,
    readings: Vec<(f64, u32)>,
    texts: HashMap<Box<str>, Vec<u32>>,
}
#[derive(Default)]
pub struct Lines {
    asked: HashMap<(u32, u32, u32, u32, u32), u32>,
    known: HashMap<(u32, u32, u32, u32, u32), Rc<Index>>,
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

impl Index {
    pub fn places(&self, judge: Judge, fold: &str) -> Option<Vec<u32>> {
        let near = |n: f64| n.abs() * 4e-15;
        let found: Vec<&[(f64, u32)]> = match judge {
            Judge::Near(n) => {
                vec![between(&self.numbers, n - near(n), n + near(n)), between(&self.readings, n, n)]
            }
            Judge::Number(By::Less | By::AtMost, n) => {
                vec![between(&self.numbers, f64::NEG_INFINITY, n + near(n))]
            }
            Judge::Number(By::More | By::AtLeast, n) => vec![between(&self.numbers, n - near(n), f64::INFINITY)],
            Judge::Words { turned: false, .. } => return Some(self.texts.get(fold).cloned().unwrap_or_default()),
            _ => return None,
        };
        let mut places: Vec<u32> = found.iter().flat_map(|part| part.iter().map(|(_, place)| *place)).collect();
        places.sort_unstable();
        Some(places)
    }
}
impl Engine {
    pub fn index(&mut self, range: &Range) -> Option<Rc<Index>> {
        let (rows, columns) = self.store.extent(range);
        if range.rows() != 1 && range.columns() != 1 || rows.max(columns) < SHORTEST {
            return None;
        }
        let key = (range.sheet, range.from_row, range.from_column, range.to_row, range.to_column);
        if let Some(known) = self.lines.known.get(&key) {
            return Some(known.clone());
        }
        let asked = self.lines.asked.entry(key).or_default();
        *asked += 1;
        if *asked < 3 {
            return None;
        }
        let mut settled = true;
        let mut filled = Vec::new();
        self.store.each_filled(range, |id, marks, bits| {
            settled = marks & STEP == DONE;
            filled.push((id, crate::store::scalar_of(marks, bits)));
            settled
        });
        if !settled {
            return None;
        }
        let mut made = Index::default();
        for (id, value) in filled {
            let (_, row, column) = self.store.place(id);
            let place = row - range.from_row + column - range.from_column;
            match value {
                Scalar::Number(n) => made.numbers.push((n, place)),
                Scalar::Text(text) => {
                    if let Some(n) = self.words.number(text) {
                        made.readings.push((n, place));
                    }
                    let fold = self.words.at(text).to_lowercase().into_boxed_str();
                    made.texts.entry(fold).or_default().push(place);
                }
                _ => {}
            }
        }
        made.numbers.sort_by(|a, b| a.0.total_cmp(&b.0));
        made.readings.sort_by(|a, b| a.0.total_cmp(&b.0));
        let made = Rc::new(made);
        self.lines.known.insert(key, made.clone());
        Some(made)
    }
    pub fn places(&mut self, range: &Range, judge: Judge) -> Option<Vec<u32>> {
        let index = self.index(range)?;
        let fold = match judge {
            Judge::Words { text, .. } => self.words.at(text).to_lowercase(),
            _ => String::new(),
        };
        index.places(judge, &fold)
    }
}
