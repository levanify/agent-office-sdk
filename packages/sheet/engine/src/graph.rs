use std::collections::HashMap;
use std::rc::Rc;

use crate::engine::Engine;
use crate::program::{MOST_COLUMNS, MOST_ROWS, Reference, Shape};
use crate::scalar::Range;
use crate::store::{NOWHERE, SIDE, Store, THEIRS};

const FANOUT: usize = 16;
const MOST_LOOSE: usize = 1024;

#[derive(Clone, Copy)]
pub struct Box4 {
    pub from_row: u32,
    pub from_column: u32,
    pub to_row: u32,
    pub to_column: u32,
}
impl Box4 {
    pub fn one(row: u32, column: u32) -> Self {
        Box4 { from_row: row, from_column: column, to_row: row, to_column: column }
    }
    pub fn each(self, mut take: impl FnMut(u32, u32)) {
        for row in self.from_row..=self.to_row {
            for column in self.from_column..=self.to_column {
                take(row, column);
            }
        }
    }
    pub fn stands_on(&self, other: Box4) -> bool {
        self.from_column == other.from_column && self.to_column == other.to_column
    }
    fn crosses(&self, other: &Box4) -> bool {
        self.from_row <= other.to_row
            && other.from_row <= self.to_row
            && self.from_column <= other.to_column
            && other.from_column <= self.to_column
    }
    pub fn meets(&self, row: u32, column: u32) -> bool {
        self.from_row <= row && row <= self.to_row && self.from_column <= column && column <= self.to_column
    }
    fn with(self, other: Box4) -> Self {
        Box4 {
            from_row: self.from_row.min(other.from_row),
            from_column: self.from_column.min(other.from_column),
            to_row: self.to_row.max(other.to_row),
            to_column: self.to_column.max(other.to_column),
        }
    }
}
#[derive(Clone, Copy)]
struct Run {
    sheet: u32,
    shape: u32,
    area: Box4,
}
#[derive(Clone, Copy)]
struct Use {
    covers: Box4,
    run: u32,
    reference: u32,
}
#[derive(Default)]
struct Tree {
    uses: Vec<Use>,
    levels: Vec<Vec<Box4>>,
}
impl Tree {
    fn build(mut uses: Vec<Use>) -> Self {
        uses.sort_unstable_by_key(|u| u.covers.from_row as u64 + u.covers.to_row as u64);
        let slices = ((uses.len() as f64 / FANOUT as f64).sqrt().ceil() as usize).max(1);
        for slice in uses.chunks_mut((slices * FANOUT).max(1)) {
            slice.sort_unstable_by_key(|u| u.covers.from_column + u.covers.to_column);
        }
        let join = |boxes: &[Box4]| boxes.iter().copied().reduce(Box4::with);
        let mut levels: Vec<Vec<Box4>> = Vec::new();
        let first: Vec<Box4> = uses.iter().map(|u| u.covers).collect();
        let mut below: Vec<Box4> = first.chunks(FANOUT).filter_map(join).collect();
        while below.len() > 1 {
            let above = below.chunks(FANOUT).filter_map(join).collect();
            levels.push(std::mem::replace(&mut below, above));
        }
        levels.push(below);
        Tree { uses, levels }
    }
    fn over(&self, here: Box4, mut take: impl FnMut(&Use)) {
        let mut waiting: Vec<(usize, usize)> = vec![(self.levels.len(), 0)];
        while let Some((level, at)) = waiting.pop() {
            let from = at * FANOUT;
            if level == 0 {
                let to = (from + FANOUT).min(self.uses.len());
                self.uses[from..to].iter().filter(|u| u.covers.crosses(&here)).for_each(&mut take);
                continue;
            }
            let boxes = &self.levels[level - 1];
            let to = if level == self.levels.len() { boxes.len() } else { (from + FANOUT).min(boxes.len()) };
            for (child, area) in boxes.iter().enumerate().take(to).skip(from) {
                if area.crosses(&here) {
                    waiting.push((level - 1, child));
                }
            }
        }
    }
}
pub struct Graph {
    runs: Vec<Run>,
    trees: Vec<Tree>,
    loose: Vec<Vec<Use>>,
    lists: HashMap<u32, (u32, u32)>,
}

fn ends(from: i32, to: i32, fixed: (bool, bool), own: (u32, u32), most: i64) -> (u32, u32) {
    let at = |offset: i32, fixed: bool, own: u32| offset as i64 + if fixed { 0 } else { own as i64 };
    let all = [at(from, fixed.0, own.0), at(from, fixed.0, own.1), at(to, fixed.1, own.0), at(to, fixed.1, own.1)];
    let (least, largest) = (all.iter().min().copied().unwrap_or(1), all.iter().max().copied().unwrap_or(1));
    (least.clamp(1, most) as u32, largest.clamp(1, most) as u32)
}
fn along(place: (u32, u32), from: i32, to: i32, fixed: (bool, bool), own: (u32, u32)) -> Option<(u32, u32)> {
    let (start, end, from, to) = (place.0 as i64, place.1 as i64, from as i64, to as i64);
    let (first, last) = (own.0 as i64, own.1 as i64);
    let (low, high) = match fixed {
        (true, true) if end >= from.min(to) && start <= from.max(to) => (first, last),
        (true, true) => return None,
        (false, false) => (start - from.max(to), end - from.min(to)),
        _ => {
            let (still, moving) = if fixed.0 { (from, to) } else { (to, from) };
            if still < start {
                (start - moving, last)
            } else if still > end {
                (first, end - moving)
            } else {
                (first, last)
            }
        }
    };
    let (low, high) = (low.max(first), high.min(last));
    if low <= high { Some((low as u32, high as u32)) } else { None }
}
fn rows_fixed(reference: &Reference) -> (bool, bool) {
    (reference.fixed & 1 != 0, reference.fixed & 4 != 0)
}
fn columns_fixed(reference: &Reference) -> (bool, bool) {
    (reference.fixed & 2 != 0, reference.fixed & 8 != 0)
}

fn runs_in(store: &Store, is_shown: &[bool]) -> Vec<Run> {
    let mut runs: Vec<Run> = Vec::new();
    for (sheet, on) in store.sheets.iter().enumerate() {
        let mut above: Vec<usize> = Vec::new();
        for row in 1..=on.height {
            let mut here: Vec<usize> = Vec::new();
            let mut open: Option<(u32, u32, u32)> = None;
            let mut candidates = above.iter().peekable();
            let mut close = |open: &mut Option<(u32, u32, u32)>, runs: &mut Vec<Run>| {
                let Some((shape, from, to)) = open.take() else {
                    return;
                };
                while candidates.peek().is_some_and(|&&at| runs[at].area.from_column < from) {
                    candidates.next();
                }
                if let Some(&&at) = candidates.peek() {
                    let run = &mut runs[at];
                    if run.shape == shape && run.area.from_column == from && run.area.to_column == to {
                        run.area.to_row = row;
                        here.push(at);
                        return;
                    }
                }
                here.push(runs.len());
                let area = Box4 { from_row: row, from_column: from, to_row: row, to_column: to };
                runs.push(Run { sheet: sheet as u32, shape, area });
            };
            for &tile in on.line(row) {
                let shapes = if tile == NOWHERE { None } else { store.tiles[tile as usize].shapes.as_ref() };
                let Some(shapes) = shapes else {
                    close(&mut open, &mut runs);
                    continue;
                };
                let (tile, start) = (&store.tiles[tile as usize], ((row & (SIDE - 1)) * SIDE) as usize);
                for at in 0..SIDE {
                    let shape = shapes[start + at as usize];
                    let shape = if is_shown.get(shape as usize) == Some(&true) { NOWHERE } else { shape };
                    let column = tile.column + at;
                    match &mut open {
                        Some((known, _, to)) if *known == shape && *to + 1 == column => *to = column,
                        _ => {
                            close(&mut open, &mut runs);
                            if shape != NOWHERE {
                                open = Some((shape, column, column));
                            }
                        }
                    }
                }
            }
            close(&mut open, &mut runs);
            above = here;
        }
    }
    runs
}

fn uses_of(run: &Run, at: u32, shapes: &[Rc<Shape>], uses: &mut [Vec<Use>]) {
    for (number, reference) in shapes[run.shape as usize].references.iter().enumerate() {
        let sheet = if reference.sheet < 0 { run.sheet } else { reference.sheet as u32 };
        let Some(list) = uses.get_mut(sheet as usize) else {
            continue;
        };
        let rows = (run.area.from_row, run.area.to_row);
        let columns = (run.area.from_column, run.area.to_column);
        let (from_row, to_row) = ends(reference.from_row, reference.to_row, rows_fixed(reference), rows, MOST_ROWS);
        let (from_column, to_column) =
            ends(reference.from_column, reference.to_column, columns_fixed(reference), columns, MOST_COLUMNS);
        let covers = Box4 { from_row, from_column, to_row, to_column };
        list.push(Use { covers, run: at, reference: number as u32 });
    }
}

impl Graph {
    pub fn add(&mut self, shapes: &[Rc<Shape>], place: (u32, u32, u32), shape: u32) {
        let run = Run { sheet: place.0, shape, area: Box4::one(place.1, place.2) };
        uses_of(&run, self.runs.len() as u32, shapes, &mut self.loose);
        self.runs.push(run);
        for (tree, loose) in self.trees.iter_mut().zip(&mut self.loose) {
            if loose.len() > MOST_LOOSE {
                loose.append(&mut tree.uses);
                *tree = Tree::build(std::mem::take(loose));
            }
        }
    }
    fn over(&self, sheet: u32, here: Box4, mut take: impl FnMut(&Use)) {
        if let (Some(tree), Some(loose)) = (self.trees.get(sheet as usize), self.loose.get(sheet as usize)) {
            tree.over(here, &mut take);
            loose.iter().filter(|its| its.covers.crosses(&here)).for_each(take);
        }
    }
    pub fn stretch(&mut self, owner: u32, rows: u32, columns: u32) {
        let size = self.lists.entry(owner).or_default();
        *size = (size.0.max(rows), size.1.max(columns));
    }
    pub fn has_lists(&self) -> bool {
        !self.lists.is_empty()
    }
    pub fn list_of(&self, owner: u32, row: u32, column: u32) -> Option<Box4> {
        let &(rows, columns) = self.lists.get(&owner)?;
        Some(Box4 { from_row: row, from_column: column, to_row: row + rows - 1, to_column: column + columns - 1 })
    }
    pub fn reached_from(&self, shapes: &[Rc<Shape>], sheet: u32, area: Box4, mut take: impl FnMut(u32, u32, Box4)) {
        self.over(sheet, area, |its| {
            let run = &self.runs[its.run as usize];
            let reference = &shapes[run.shape as usize].references[its.reference as usize];
            let own_rows = (run.area.from_row, run.area.to_row);
            let own_columns = (run.area.from_column, run.area.to_column);
            let rows = along(
                (area.from_row, area.to_row),
                reference.from_row,
                reference.to_row,
                rows_fixed(reference),
                own_rows,
            );
            let columns = along(
                (area.from_column, area.to_column),
                reference.from_column,
                reference.to_column,
                columns_fixed(reference),
                own_columns,
            );
            if let (Some(rows), Some(columns)) = (rows, columns) {
                take(
                    run.sheet,
                    run.shape,
                    Box4 { from_row: rows.0, from_column: columns.0, to_row: rows.1, to_column: columns.1 },
                );
            }
        });
    }
}
impl Reference {
    pub fn range_from(&self, sheet: u32, row: u32, column: u32) -> Range {
        let (from_row, to_row) = ends(self.from_row, self.to_row, rows_fixed(self), (row, row), MOST_ROWS);
        let (from_column, to_column) =
            ends(self.from_column, self.to_column, columns_fixed(self), (column, column), MOST_COLUMNS);
        let sheet = if self.sheet < 0 { sheet } else { self.sheet as u32 };
        Range { sheet, from_row, from_column, to_row, to_column }
    }
}
impl Engine {
    pub fn taken_graph(&mut self) -> Graph {
        self.graph.take().unwrap_or_else(|| self.graphed())
    }
    fn lists(&self) -> HashMap<u32, (u32, u32)> {
        let mut found: HashMap<u32, (u32, u32)> = HashMap::new();
        if !self.shapes.iter().any(|shape| shape.shown) {
            return found;
        }
        for number in 0..self.store.tiles.len() as u32 {
            for at in 0..SIDE * SIDE {
                let id = (number << 8) | at;
                let Some(owner) = self.owner(id) else {
                    continue;
                };
                let ((_, row, column), (_, from_row, from_column)) = (self.store.place(id), self.store.place(owner));
                let size = found.entry(owner).or_default();
                *size = (size.0.max(row + 1 - from_row), size.1.max(column + 1 - from_column));
            }
        }
        found
    }
    fn graphed(&mut self) -> Graph {
        let runs = runs_in(&self.store, &self.shapes.iter().map(|shape| shape.shown).collect::<Vec<bool>>());
        let none = || self.store.sheets.iter().map(|_| Vec::new()).collect::<Vec<Vec<Use>>>();
        let mut uses = none();
        for (at, run) in runs.iter().enumerate() {
            uses_of(run, at as u32, &self.shapes, &mut uses);
        }
        let lists = self.lists();
        Graph { runs, lists, loose: none(), trees: uses.into_iter().map(Tree::build).collect() }
    }
    pub fn dependents(&mut self, sheet: u32, row: u32, column: u32, mut take: impl FnMut(u32, u32, u32) -> bool) {
        let mut is_full = false;
        let graph = self.graph.take().unwrap_or_else(|| self.graphed());
        {
            graph.over(sheet, Box4::one(row, column), |its| {
                if is_full {
                    return;
                }
                let run = &graph.runs[its.run as usize];
                let reference = &self.shapes[run.shape as usize].references[its.reference as usize];
                let own_rows = (run.area.from_row, run.area.to_row);
                let own_columns = (run.area.from_column, run.area.to_column);
                let rows = along((row, row), reference.from_row, reference.to_row, rows_fixed(reference), own_rows);
                let columns = along(
                    (column, column),
                    reference.from_column,
                    reference.to_column,
                    columns_fixed(reference),
                    own_columns,
                );
                let (Some(rows), Some(columns)) = (rows, columns) else {
                    return;
                };
                for r in rows.0..=rows.1 {
                    for c in columns.0..=columns.1 {
                        let id = self.store.id(run.sheet, r, c);
                        let is_its = self.store.marks(id) & THEIRS == 0 && self.store.shape(id) == run.shape;
                        if is_its && !take(run.sheet, r, c) {
                            is_full = true;
                            return;
                        }
                    }
                }
            });
        }
        let owner = self.store.id(sheet, row, column);
        if let Some(&(rows, columns)) = graph.lists.get(&owner) {
            'all: for r in row..row + rows {
                for c in column..column + columns {
                    let id = self.store.id(sheet, r, c);
                    let is_theirs = id == NOWHERE || self.store.marks(id) & THEIRS != 0;
                    if !is_full && !is_theirs && self.owner(id) == Some(owner) && !take(sheet, r, c) {
                        break 'all;
                    }
                }
            }
        }
        self.graph = Some(graph);
    }
    pub fn sizes(&mut self) -> (usize, usize) {
        let graph = self.graph.take().unwrap_or_else(|| self.graphed());
        let found = (graph.runs.len(), graph.trees.iter().map(|tree| tree.uses.len()).sum());
        self.graph = Some(graph);
        found
    }
}
