use std::cell::RefCell;
use std::collections::{HashMap, HashSet};
use std::rc::Rc;

use crate::ahead::Ahead;
use crate::calm::Calm;
use crate::change::Change;
use crate::formats::Format;
use crate::graph::Graph;
use crate::later::Later;
use crate::lines::Lines;
use crate::lists::{Lists, shown};
use crate::maths::agree;
use crate::memory::Memory;
use crate::places::Places;
use crate::program::Shape;
use crate::scalar::{Block, Failure, Found, Range, Scalar, Stop, Value};
use crate::steps::Steps;
use crate::store::{DONE, JOINED, NOWHERE, STEP, Store, UNSURE, WAITING, WORKING, scalar_of};
use crate::words::Words;

const HELD: u32 = 0;
const MOST_STEPS: u64 = 1_500_000_000;
const FEW_STEPS: u64 = 8_000;
const AGAIN_STEPS: u64 = 20_000_000;
const USUAL_LENGTH: usize = 256;
const PENDING: u32 = u32::MAX;

#[derive(Clone, Copy)]
struct Step {
    id: u32,
    low: u32,
    entry: u32,
}

pub struct Frame {
    pub sheet: u32,
    pub row: u32,
    pub column: u32,
    pub shape: Rc<Shape>,
    pub words: RefCell<Vec<Option<Value>>>,
    pub given: RefCell<Vec<(u32, Option<Value>)>>,
}
#[derive(PartialEq, Eq)]
pub enum Next {
    Finished,
    Worked,
    Ask(u32),
}
#[derive(Clone, Copy, PartialEq, Eq)]
pub enum Answer {
    Settled,
    Waits,
    Unsettled,
    Later,
    Grown,
}

#[derive(Default)]
pub struct Engine {
    pub store: Store,
    pub words: Words,
    pub shapes: Vec<Rc<Shape>>,
    pub lines: Lines,
    pub steps: Steps,
    pub saw_open: bool,
    pub graph: Option<Graph>,
    pub date1904: bool,
    pub legacy_text: bool,
    pub differing: Vec<u32>,
    pub unsure: Vec<u32>,
    pub spare: Vec<Scalar>,
    pub told: Scalar,
    pub needs: Vec<u32>,
    low: u32,
    here: u32,
    saw_itself: bool,
    is_unsure: bool,
    is_firm: bool,
    pub hurries: bool,
    path: Vec<Step>,
    entered: u32,
    places: Places,
    joined: Vec<(u32, u32, Scalar)>,
    from: (u32, u32, u32),
    pub circle: Vec<u32>,
    pub closing: Option<Scalar>,
    pub strict: bool,
    pub told_block: Option<(u32, u32, Vec<Scalar>)>,
    pub order: u32,
    spent: u64,
    spent_before: u64,
    most: u64,
    too_long: HashSet<u32>,
    pub saved: HashMap<u32, Scalar>,
    pub change: Change,
    pub calm: Calm,
    pub ahead: Ahead,
    pub lists: Lists,
    pub later: Later,
    pub depth: u32,
    pub memory: Memory,
    pub nested: u32,
    pub formats: HashMap<u32, Option<Rc<Format>>>,
}

impl Engine {
    pub fn look(&mut self, id: u32) -> Found<Scalar> {
        if id == NOWHERE {
            return Ok(Scalar::Null);
        }
        let marks = self.store.marks(id);
        if marks & UNSURE != 0 {
            self.is_unsure = true;
            if !self.later.has(id) {
                self.is_firm = true;
            } else if self.hurries {
                return Err(Stop::Late);
            }
        }
        if marks & STEP == DONE {
            return Ok(self.store.value(id));
        }
        if marks & STEP == WAITING || self.strict && self.places.get(id) != Some(HELD) {
            self.needs.push(id);
            return Err(Stop::Need);
        }
        if id == self.here {
            self.saw_itself = true;
        } else if let Some(low) = self.places.get(id) {
            self.low = self.low.min(low);
        }
        Ok(self.store.value(id))
    }
    pub fn read(&mut self, range: &Range, down: u32, right: u32) -> Found<Scalar> {
        let id = self.store.id(range.sheet, range.from_row + down, range.from_column + right);
        self.look(id)
    }
    pub fn visit(&mut self, range: &Range, mut take: impl FnMut(Scalar, u32) -> bool) -> Found<()> {
        let (needs, places, low) = (&mut self.needs, &self.places, &mut self.low);
        let strict = self.strict;
        let (here, saw_itself, is_unsure) = (self.here, &mut self.saw_itself, &mut self.is_unsure);
        let (later, is_firm, hurries) = (&self.later, &mut self.is_firm, self.hurries);
        let mut is_late = false;
        let before = needs.len();
        let mut passed = 0u32;
        let saw_open = &mut self.saw_open;
        self.store.each_filled(range, |id, marks, bits| {
            passed += 1;
            if marks & (STEP | UNSURE) != 0 {
                *saw_open = true;
                if marks & UNSURE != 0 {
                    *is_unsure = true;
                    let is_later = later.has(id);
                    *is_firm |= !is_later;
                    if is_later && hurries {
                        is_late = true;
                        return false;
                    }
                }
                match marks & STEP {
                    DONE => {}
                    step if step == WAITING || strict && places.get(id) != Some(HELD) => {
                        needs.push(id);
                        return true;
                    }
                    _ if id == here => *saw_itself = true,
                    _ => *low = places.get(id).map_or(*low, |its| its.min(*low)),
                }
            }
            needs.len() > before || take(scalar_of(marks, bits), id)
        });
        if is_late {
            needs.truncate(before);
            return Err(Stop::Late);
        }
        if needs.len() > before {
            return Err(Stop::Need);
        }
        self.spend(passed)
    }
    pub fn written(&mut self, text: &str) -> Found<Scalar> {
        if text.len() > USUAL_LENGTH {
            self.spend(text.len() as u32 * 3)?;
        }
        Ok(Scalar::Text(self.words.of(text)))
    }
    pub fn spent(&self) -> u64 {
        self.spent
    }
    pub fn spend(&mut self, steps: u32) -> Found<()> {
        self.spent += steps as u64;
        let is_over = self.spent > self.most && self.spent - self.spent_before > FEW_STEPS;
        if is_over { Err(Stop::Later) } else { Ok(()) }
    }

    pub fn gather(&mut self, range: &Range) -> Found<bool> {
        let (needs, strict, places) = (&mut self.needs, self.strict, &self.places);
        let before = needs.len();
        let (mut unsure, mut open, mut firm) = (false, false, false);
        let later = &self.later;
        self.store.each_filled(range, |id, marks, _| {
            if marks & UNSURE != 0 {
                unsure = true;
                firm |= !later.has(id);
            }
            open |= marks & STEP != DONE;
            if marks & STEP == WAITING || strict && marks & STEP != DONE && places.get(id) != Some(HELD) {
                needs.push(id);
            }
            true
        });
        if needs.len() > before {
            return Err(Stop::Need);
        }
        self.is_unsure |= unsure;
        self.is_firm |= firm;
        self.later.reads += u32::from(unsure && !firm);
        Ok(unsure || open)
    }

    pub fn next(&mut self) -> Next {
        let Some(&Step { id, low, .. }) = self.path.last() else {
            return self.find_next();
        };
        if low == PENDING {
            if self.store.step(id) != WAITING {
                self.path.pop();
                return Next::Worked;
            }
            if self.change.is_open && self.makes_ready(id) {
                return Next::Worked;
            }
            self.entered += 1;
            let entry = self.entered;
            self.store.set_step(id, WORKING);
            self.places.insert(id, entry);
            self.path.pop();
            self.path.push(Step { id, low: entry, entry });
            self.low = entry;
        } else {
            self.low = low;
        }
        self.here = id;
        self.spent_before = self.spent;
        let is_again = !self.too_long.is_empty() && self.too_long.contains(&id);
        self.most = if is_again { MOST_STEPS.min(self.spent + AGAIN_STEPS) } else { MOST_STEPS };
        self.saw_itself = false;
        (self.is_unsure, self.is_firm) = (false, false);
        if self.stands_still(id) {
            let value = self.store.value(id);
            self.finish(id, Some(value));
            return Next::Worked;
        }
        self.lists.is_welcome = true;
        self.lists.offered = None;
        self.depth = 0;
        self.nested = 0;
        self.hurries = self.change.is_open;
        let found = self.work(id);
        self.note_length(id, is_again, &found);
        self.hurries = false;
        self.lists.is_welcome = false;
        let grew = std::mem::take(&mut self.lists.grew) && self.later.is_on && !self.is_unsure;
        if let (Ok(first), Some(list)) = (&found, self.lists.made.take()) {
            return self.finish_list(id, *first, &list);
        }
        match found {
            Err(Stop::Need) => self.wait(),
            Err(Stop::Late) => self.finish(id, None),
            Err(_) if self.is_unsure && !self.is_firm => self.finish(id, None),
            Err(Stop::Later | Stop::Many | Stop::Instead) if grew => {
                self.is_unsure = true;
                self.finish(id, None);
                self.later.heads.push(id);
            }
            Err(Stop::Later | Stop::Many | Stop::Instead) => return Next::Ask(id),
            Ok(value) => self.finish(id, Some(value)),
            Err(Stop::Fail(failure)) => self.finish(id, Some(Scalar::Failure(failure))),
        }
        Next::Worked
    }
    fn note_length(&mut self, id: u32, is_again: bool, found: &Found<Scalar>) {
        self.most = MOST_STEPS;
        if is_again && found.is_ok() {
            self.too_long.remove(&id);
        } else if matches!(found, Err(Stop::Later)) && self.spent - self.spent_before > AGAIN_STEPS {
            self.too_long.insert(id);
        }
    }
    fn finish_list(&mut self, id: u32, first: Scalar, list: &Block) -> Next {
        let is_looped = self.is_looped();
        let is_unsure = self.is_unsure;
        self.finish(id, Some(first));
        if is_looped {
            self.show_list(id, list, true);
        } else if !is_unsure {
            self.spread_list(id, list);
        }
        Next::Worked
    }
    pub fn start_again(&mut self) {
        self.path.clear();
        self.ahead = Ahead::default();
        self.joined.clear();
        self.places.clear();
        self.needs.clear();
        self.circle.clear();
        self.saved.clear();
        self.differing = Vec::new();
        self.told_block = None;
        self.strict = false;
        (self.spent, self.spent_before, self.most) = (0, 0, MOST_STEPS);
    }
    fn find_next(&mut self) -> Next {
        if self.change.is_open {
            return self.next_changing();
        }
        let (mut sheet, mut row, mut column) = self.from;
        while let Some(on) = self.store.sheets.get(sheet as usize) {
            while row <= on.height {
                if let Some(id) = self.store.next_waiting(sheet, row, column) {
                    self.from = (sheet, row, self.store.place(id).2 + 1);
                    self.enter(id);
                    return Next::Worked;
                }
                (row, column) = (row + 1, 0);
            }
            (sheet, row, column) = (sheet + 1, 0, 0);
        }
        self.from = (sheet, row, column);
        self.places.clear();
        Next::Finished
    }
    pub fn answered(&mut self, id: u32, answer: Answer) {
        match answer {
            Answer::Grown if self.later.is_on => {
                self.answered(id, Answer::Later);
                self.later.heads.push(id);
            }
            Answer::Waits => self.wait(),
            Answer::Settled | Answer::Grown => {
                let told = self.told;
                self.finish(id, None);
                let is_circle = self.store.marks(id) & STEP == JOINED || !self.circle.is_empty();
                if is_circle && self.is_calm_wanted() {
                    self.calm.asked.insert(id);
                }
                if self.store.marks(id) & STEP == JOINED {
                    self.store.set_value(id, told);
                    self.show_first(id);
                } else if !self.circle.is_empty() {
                    self.closing = Some(told);
                    self.calm.told = self.told_to(id);
                } else if self.store.marks(id) & (STEP | UNSURE) == 0 {
                    self.note_if_changed(id, self.store.value(id), told);
                    self.store.set_value(id, told);
                    self.spread_told(id);
                }
                if answer == Answer::Grown {
                    self.put_off_head(id);
                }
            }
            Answer::Unsettled => {
                self.told_block = None;
                (self.is_unsure, self.is_firm) = (true, true);
                self.finish(id, None);
            }
            Answer::Later => {
                self.told_block = None;
                self.is_unsure = true;
                self.finish(id, None);
            }
        }
    }
    pub fn spread_told(&mut self, id: u32) {
        for (its, value) in self.told_to(id) {
            self.keep(its, value);
            if self.store.step(its) == WAITING {
                self.store.set_step(its, DONE);
            }
        }
    }
    fn show_first(&mut self, id: u32) {
        for (its, value) in self.told_to(id) {
            let was = self.store.value(its);
            self.saved.entry(its).or_insert(was);
            self.store.set_value(its, value);
        }
    }
    fn told_to(&mut self, id: u32) -> Vec<(u32, Scalar)> {
        let Some((_, columns, values)) = self.told_block.take() else {
            return Vec::new();
        };
        let (sheet, row, column) = self.store.place(id);
        let mut found = Vec::with_capacity(values.len());
        for (at, &value) in values.iter().enumerate().skip(1) {
            let its = self.store.id(sheet, row + at as u32 / columns, column + at as u32 % columns);
            if self.owner(its) == Some(id) && matches!(self.store.step(its), WAITING | WORKING) {
                found.push((its, value));
            }
        }
        found
    }
    pub fn solved(&mut self, ids: &[u32], is_solved: bool) {
        self.needs.clear();
        if !is_solved {
            self.is_firm = true;
            for &id in ids {
                self.doubt(id);
            }
        }
    }
    pub fn hold(&mut self, members: &[u32], is_held: bool) {
        for &id in members {
            self.store.set_step(id, if is_held { WORKING } else { DONE });
            if is_held {
                self.places.insert(id, HELD);
            } else {
                self.places.remove(id);
            }
        }
        self.strict = is_held;
    }
    pub fn work_needs(&mut self) -> bool {
        let needs = std::mem::take(&mut self.needs);
        self.strict = false;
        let is_done = needs.iter().all(|&id| self.work_now(id));
        self.strict = true;
        self.needs = if is_done { Vec::new() } else { needs };
        is_done
    }
    fn work_now(&mut self, id: u32) -> bool {
        match self.store.step(id) {
            DONE => return true,
            WAITING => {}
            _ => return false,
        }
        let (deep, joined) = (self.path.len(), self.joined.len());
        self.enter(id);
        while self.path.len() > deep {
            let is_alone = matches!(self.next(), Next::Worked) && self.circle.is_empty() && self.joined.len() == joined;
            if !is_alone {
                self.leave(deep, joined);
                return false;
            }
        }
        true
    }
    pub fn path_length(&self) -> usize {
        self.path.len()
    }
    pub fn is_looped(&self) -> bool {
        let entry = self.path.last().map_or(0, |top| top.entry);
        self.low < entry || self.saw_itself || self.joined.last().is_some_and(|&(_, joined, _)| joined >= entry)
    }
    pub fn joined_length(&self) -> usize {
        self.joined.len()
    }
    pub fn is_unsure(&self) -> bool {
        self.is_unsure
    }
    pub fn leave(&mut self, deep: usize, joined: usize) {
        self.circle.clear();
        let left: Vec<u32> = self.path.drain(deep.min(self.path.len())..).map(|step| step.id).collect();
        let tied: Vec<u32> = self.joined.drain(joined.min(self.joined.len())..).map(|(id, _, _)| id).collect();
        for id in left.into_iter().chain(tied) {
            if self.store.step(id) != DONE {
                self.store.set_step(id, WAITING);
                self.places.remove(id);
            }
        }
    }
    pub fn work_held(&mut self, id: u32) -> Found<Scalar> {
        (self.here, self.low, self.spent_before, self.most) = (id, HELD, self.spent, MOST_STEPS);
        (self.saw_itself, self.is_unsure, self.is_firm) = (false, false, false);
        self.lists.is_welcome = true;
        self.lists.made = None;
        let found = self.work(id);
        self.lists.is_welcome = false;
        found
    }
    pub fn enter(&mut self, id: u32) {
        self.path.push(Step { id, low: PENDING, entry: PENDING });
    }
    fn wait(&mut self) {
        if let Some(top) = self.path.last_mut() {
            top.low = self.low;
        }
        let mut needs = std::mem::take(&mut self.needs);
        for &need in needs.iter().rev() {
            if self.store.step(need) == WAITING {
                self.enter(need);
            }
        }
        needs.clear();
        self.needs = needs;
    }
    fn doubt(&mut self, id: u32) {
        if !self.is_firm {
            return self.put_off(id);
        }
        self.join_unsure(id, true);
        self.unsure.push(id);
    }
    fn finish(&mut self, id: u32, found: Option<Scalar>) {
        let (low, entry) = (self.low, self.path.pop().map_or(0, |top| top.entry));
        if low < entry {
            let was = self.store.value(id);
            self.store.set_step(id, JOINED);
            if let Some(value) = found {
                self.store.set_value(id, value);
            }
            if self.is_unsure {
                self.join_unsure(id, self.is_firm);
            }
            self.places.insert(id, low);
            self.joined.push((id, entry, was));
            return;
        }
        self.places.remove(id);
        self.order += 1;
        self.close(id);
        let mut is_unsure = self.is_unsure;
        let mut members = vec![id];
        let mut before = Vec::new();
        while let Some(&(member, its, was)) = self.joined.last() {
            if its < entry {
                break;
            }
            self.joined.pop();
            self.places.remove(member);
            self.close(member);
            if self.store.marks(member) & UNSURE != 0 {
                is_unsure = true;
                self.is_firm |= !self.later.has(member);
            }
            members.push(member);
            before.push((member, was));
        }
        if is_unsure {
            if !self.is_firm {
                for (member, was) in before {
                    self.store.set_value(member, was);
                }
            }
            for member in members {
                self.doubt(member);
            }
        } else if members.len() > 1 || self.saw_itself {
            if self.is_calm_wanted() {
                before.push((id, self.store.value(id)));
                self.calm.before = before;
            }
            self.circle = members;
            self.closing = found;
        } else if let Some(value) = found {
            self.keep(id, value);
        }
    }
    fn close(&mut self, id: u32) {
        self.store.set_step(id, DONE);
        if !self.change.is_open {
            self.store.set_order(id, self.order);
        }
    }
    pub fn keep(&mut self, id: u32, value: Scalar) {
        let was = self.saved.remove(&id).unwrap_or_else(|| self.store.value(id));
        let same = match (was, value) {
            (Scalar::Number(a), Scalar::Number(b)) => agree(a, b),
            (a, b) => a == b,
        };
        if !same {
            self.differing.push(id);
        }
        self.note_if_changed(id, was, value);
        self.store.set_value(id, value);
    }
    fn work(&mut self, id: u32) -> Found<Scalar> {
        let shape = self.shapes[self.store.shape(id) as usize].clone();
        if !shape.ours {
            return Err(Stop::Later);
        }
        if shape.shown {
            let owner = self.owner(id).unwrap_or(NOWHERE);
            self.look(owner)?;
            return Ok(self.store.value(id));
        }
        let (sheet, row, column) = self.store.place(id);
        let frame = Frame { sheet, row, column, shape, words: Default::default(), given: Default::default() };
        self.memory.clear();
        let value = match self.eval(&frame, frame.shape.top) {
            Err(Stop::Fail(failure)) if frame.shape.arrays => Value::One(Scalar::Failure(failure)),
            found => found?,
        };
        if frame.shape.arrays && value.many() {
            let block = self.block(&frame, &value)?;
            return self.makes_list(id, block);
        }
        if frame.shape.arrays && self.had_list(id) {
            self.lists.grew = self.may_list(id);
            return Err(Stop::Later);
        }
        self.one(&frame, &value).map(shown)
    }
    pub fn one(&mut self, frame: &Frame, value: &Value) -> Found<Scalar> {
        match value {
            Value::One(scalar) => Ok(*scalar),
            Value::LeftOut => Ok(Scalar::Null),
            Value::Block(block) => Ok(block.at(0, 0)),
            Value::Lambda(_) => Ok(Scalar::Failure(Failure::CALCULATION)),
            Value::Range(range) => {
                if range.single() {
                    self.read(range, 0, 0)
                } else if range.columns() == 1 && frame.row >= range.from_row && frame.row <= range.to_row {
                    self.read(range, frame.row - range.from_row, 0)
                } else if range.rows() == 1 && frame.column >= range.from_column && frame.column <= range.to_column {
                    self.read(range, 0, frame.column - range.from_column)
                } else {
                    Ok(Scalar::Failure(Failure::Value))
                }
            }
        }
    }
    pub fn put_formula(&mut self, id: u32, shape: u32) {
        self.put_shape(id, shape);
        self.store.set_step(id, WAITING);
    }
}
