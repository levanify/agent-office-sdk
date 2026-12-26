use std::collections::{HashMap, HashSet};
use std::rc::Rc;

use crate::scalar::{Block, Range};

pub const WORTH_KEEPING: usize = 64;
const MOST_KEPT: usize = 4_000_000;

#[derive(Clone, PartialEq, Eq, Hash)]
enum Input {
    Kept(usize),
    One(u8, u64),
}
#[derive(PartialEq, Eq, Hash)]
pub struct Step {
    name: u32,
    inputs: Vec<Input>,
}
#[derive(Default)]
pub struct Steps {
    ranges: HashMap<Range, Rc<Block>>,
    results: HashMap<Step, Rc<Block>>,
    kept: HashSet<usize>,
    size: usize,
}

fn name_of(block: &Rc<Block>) -> usize {
    Rc::as_ptr(block) as usize
}

impl Steps {
    pub fn clear(&mut self) {
        *self = Steps::default();
    }
    fn make_room(&mut self) {
        if self.size > MOST_KEPT {
            self.clear();
        }
    }
    fn keep(&mut self, block: &Rc<Block>) {
        self.size += block.values.len();
        self.kept.insert(name_of(block));
    }
    pub fn range(&self, range: &Range) -> Option<Rc<Block>> {
        self.ranges.get(range).cloned()
    }
    pub fn keep_range(&mut self, range: Range, block: &Rc<Block>) {
        self.make_room();
        self.keep(block);
        self.ranges.insert(range, block.clone());
    }
    pub fn step(&self, name: u32, blocks: &[Rc<Block>]) -> Option<Step> {
        let mut inputs = Vec::with_capacity(blocks.len());
        let mut is_large = false;
        for block in blocks {
            inputs.push(if let [one] = block.values.as_slice() {
                let (tag, bits) = one.pack();
                Input::One(tag, bits)
            } else if self.kept.contains(&name_of(block)) {
                is_large = true;
                Input::Kept(name_of(block))
            } else {
                return None;
            });
        }
        is_large.then_some(Step { name, inputs })
    }
    pub fn known(&self, step: &Step) -> Option<Rc<Block>> {
        self.results.get(step).cloned()
    }
    pub fn keep_step(&mut self, step: Step, block: &Rc<Block>) {
        self.make_room();
        let is_known = step.inputs.iter().all(|input| !matches!(input, Input::Kept(at) if !self.kept.contains(at)));
        if is_known {
            self.keep(block);
            self.results.insert(step, block.clone());
        }
    }
}
