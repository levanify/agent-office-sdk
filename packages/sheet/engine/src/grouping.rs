use std::collections::HashMap;
use std::rc::Rc;

use crate::engine::{Engine, Frame};
use crate::functions::Function;
use crate::inputs::Inputs;
use crate::scalar::{Block, Failure, Found, Lambda, Scalar, Stop, Value};

const HEADED_WAYS: f64 = 3.0;

struct Heading {
    from: u32,
    is_shown: bool,
    is_made: bool,
}
struct Line {
    first: u32,
    level: u32,
    places: Vec<u32>,
}
struct Grouping<'a> {
    fields: Rc<Block>,
    values: Rc<Block>,
    orders: Vec<i64>,
    run: Rc<Lambda>,
    own: &'a Frame,
    all: Vec<u32>,
    totals: u32,
    is_top: bool,
}

fn heading(said: Option<f64>, values: &Block, has_several: bool) -> Option<Heading> {
    let Some(said) = said else {
        let has = values.rows > 1
            && matches!(values.at(0, 0), Scalar::Text(_))
            && matches!(values.at(1, 0), Scalar::Number(_));
        return Some(Heading { from: has as u32, is_shown: has && has_several, is_made: false });
    };
    let which = said.trunc();
    (0.0..=HEADED_WAYS).contains(&which).then(|| Heading {
        from: which as u32 % 2,
        is_shown: which > 1.0,
        is_made: which == 2.0,
    })
}
fn given_block(engine: &mut Engine, frame: &Frame, given: &Inputs, at: usize) -> Found<Option<Rc<Block>>> {
    match given.value_at(at) {
        None | Some(Value::LeftOut) => Ok(None),
        Some(value) => engine.block(frame, &value).map(Some),
    }
}

impl Engine {
    fn said(&mut self, text: &str) -> Scalar {
        Scalar::Text(self.words.of(text))
    }
    pub fn grouped_by(&mut self, frame: &Frame, _: Function, given: &Inputs) -> Found<Value> {
        let (fields, values, run) = (given.block(0), given.block(1), given.lambda(2));
        let failed = |failure| Err(Stop::Fail(failure));
        if fields.rows != values.rows {
            return failed(Failure::Value);
        }
        let headed = heading(given.number_at(3), &values, fields.columns > 1);
        let sorting = given_block(self, frame, given, 5)?;
        let filter = given_block(self, frame, given, 6)?;
        let is_flat = given.number(7, 0.0).trunc() == 1.0;
        let depth = given.number(4, 1.0).trunc();
        let (columns, wide) = (fields.columns, fields.columns + values.columns);
        let Some(headed) = headed.filter(|_| depth.abs() <= if is_flat { 1.0 } else { columns as f64 }) else {
            return failed(Failure::Value);
        };
        let mut orders = Vec::new();
        for &value in sorting.iter().flat_map(|block| &block.values) {
            let order = self.number(value)?.trunc();
            if order == 0.0 || order.abs() > wide as f64 {
                return failed(Failure::Value);
            }
            orders.push(order as i64);
        }
        let all = self.places_kept(fields.rows, headed.from, filter.as_deref())?;
        if all.is_empty() {
            return failed(Failure::CALCULATION);
        }
        let own = Self::frame_for(frame, &run);
        let totals = depth.abs() as u32;
        let grouping = Grouping { fields, values, orders, run, own: &own, all, totals, is_top: depth < 0.0 };
        let mut lines = Vec::new();
        if is_flat {
            let shown: Vec<u32> = (0..columns).collect();
            for places in self.ordered(&grouping, &grouping.all, &shown)? {
                lines.push(Line { first: places[0], level: columns, places });
            }
        } else {
            self.walk_groups(&grouping, &grouping.all, 0, &mut lines)?;
        }
        if totals > 0 {
            let whole = Line { first: 0, level: 0, places: grouping.all.clone() };
            lines.insert(if grouping.is_top { 0 } else { lines.len() }, whole);
        }
        self.group_lines(&grouping, &headed, &lines)
    }
    fn places_kept(&mut self, rows: u32, from: u32, filter: Option<&Block>) -> Found<Vec<u32>> {
        let Some(filter) = filter else { return Ok((from..rows).collect()) };
        let length = filter.rows.max(filter.columns);
        if filter.rows.min(filter.columns) != 1 || length != rows && length != rows - from {
            return Err(Stop::Fail(Failure::Value));
        }
        let shift = if length == rows { 0 } else { from };
        let mut kept = Vec::new();
        for place in from..rows {
            if self.number(filter.values[(place - shift) as usize])? != 0.0 {
                kept.push(place);
            }
        }
        Ok(kept)
    }
    fn worth(&mut self, grouping: &Grouping, places: &[u32], column: u32) -> Found<Scalar> {
        self.spend(places.len() as u32)?;
        let taken = |places: &[u32]| {
            let values: Vec<Scalar> = places.iter().map(|&row| grouping.values.at(row, column)).collect();
            Value::block(values.len() as u32, 1, values)
        };
        let mut inputs = vec![taken(places)];
        if grouping.run.least == 2 {
            inputs.push(taken(&grouping.all));
        }
        let found = self.apply_in(grouping.own, &grouping.run, inputs)?;
        self.only_one(grouping.own, &found)
    }
    fn ordered(&mut self, grouping: &Grouping, from: &[u32], shown: &[u32]) -> Found<Vec<Vec<u32>>> {
        self.spend(from.len() as u32)?;
        let fields = &grouping.fields;
        let mut known: HashMap<Vec<(u8, u64)>, usize> = HashMap::new();
        let mut groups: Vec<Vec<u32>> = Vec::new();
        for &place in from {
            let key = shown.iter().map(|&column| self.key_of(fields.at(place, column))).collect::<Found<Vec<_>>>()?;
            let at = *known.entry(key).or_insert(groups.len());
            if at == groups.len() {
                groups.push(vec![place]);
            } else {
                groups[at].push(place);
            }
        }
        let field = |groups: &[Vec<u32>], column: u32| groups.iter().map(|its| fields.at(its[0], column)).collect();
        let mut levels: Vec<(Vec<Scalar>, bool)> = Vec::new();
        for &order in &grouping.orders {
            let column = order.unsigned_abs() as u32 - 1;
            if column >= fields.columns {
                let worths = groups.iter().map(|its| self.worth(grouping, its, column - fields.columns));
                levels.push((worths.collect::<Found<Vec<_>>>()?, order > 0));
            } else if shown.contains(&column) {
                levels.push((field(&groups, column), order > 0));
            }
        }
        levels.extend(shown.iter().map(|&column| (field(&groups, column), true)));
        let places = self.sorted(groups.len() as u32, &levels);
        Ok(places.into_iter().map(|at| std::mem::take(&mut groups[at as usize])).collect())
    }
    fn walk_groups(&mut self, grouping: &Grouping, from: &[u32], level: u32, lines: &mut Vec<Line>) -> Found<()> {
        let columns = grouping.fields.columns;
        for places in self.ordered(grouping, from, &[level])? {
            let first = places[0];
            if level == columns - 1 {
                lines.push(Line { first, level: columns, places });
                continue;
            }
            let has_total = level + 1 < grouping.totals;
            if has_total && grouping.is_top {
                lines.push(Line { first, level: level + 1, places: places.clone() });
            }
            self.walk_groups(grouping, &places, level + 1, lines)?;
            if has_total && !grouping.is_top {
                lines.push(Line { first, level: level + 1, places });
            }
        }
        Ok(())
    }
    fn group_lines(&mut self, grouping: &Grouping, headed: &Heading, lines: &[Line]) -> Found<Value> {
        let Grouping { fields, values, .. } = grouping;
        let nothing = self.said("");
        let mut found = Vec::new();
        if headed.is_shown {
            for (block, word) in [(fields, "Row Field"), (values, "Value")] {
                for column in 0..block.columns {
                    found.push(match headed {
                        Heading { is_made: true, .. } => self.said(&format!("{word} {}", column + 1)),
                        Heading { from: 1, .. } => match block.at(0, column) {
                            Scalar::Null if word == "Value" => nothing,
                            other => other,
                        },
                        _ => nothing,
                    });
                }
            }
        }
        for line in lines {
            for column in 0..fields.columns {
                found.push(if column < line.level {
                    fields.at(line.first, column)
                } else if line.level == 0 && column == 0 {
                    self.said(if grouping.totals > 1 { "Grand Total" } else { "Total" })
                } else {
                    nothing
                });
            }
            for column in 0..values.columns {
                found.push(self.worth(grouping, &line.places, column)?);
            }
        }
        let wide = fields.columns + values.columns;
        Ok(Value::block(found.len() as u32 / wide, wide, found))
    }
}
