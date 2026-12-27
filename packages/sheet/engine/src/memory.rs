use std::collections::{HashMap, HashSet};
use std::hash::{DefaultHasher, Hash, Hasher};
use std::rc::Rc;

use crate::engine::{Engine, Frame};
use crate::program::Node;
use crate::scalar::{Found, Value};

const WORTH_KNOWING: u64 = 20_000;
const MOST_KNOWN: usize = 4_000_000;

struct Known {
    node: u32,
    given: Vec<Value>,
    value: Value,
}
#[derive(Default)]
pub struct Memory {
    outside: HashMap<u32, Rc<[u32]>>,
    long: HashSet<u32>,
    known: HashMap<u64, Vec<Known>>,
    size: usize,
}

impl Memory {
    pub fn clear(&mut self) {
        if !self.outside.is_empty() {
            *self = Memory::default();
        }
    }
}
fn size_of(value: &Value) -> usize {
    match value {
        Value::Block(block) => block.values.len(),
        _ => 1,
    }
}
pub fn same(a: &Value, b: &Value) -> bool {
    match (a, b) {
        (Value::One(a), Value::One(b)) => a.pack() == b.pack(),
        (Value::Range(a), Value::Range(b)) => a == b,
        (Value::LeftOut, Value::LeftOut) => true,
        (Value::Block(a), Value::Block(b)) => {
            Rc::ptr_eq(a, b)
                || (a.rows, a.columns) == (b.rows, b.columns)
                    && a.values.iter().zip(&b.values).all(|(a, b)| a.pack() == b.pack())
        }
        _ => false,
    }
}
fn name_of(node: u32, given: &[Value]) -> Option<u64> {
    let mut name = DefaultHasher::new();
    node.hash(&mut name);
    for value in given {
        match value {
            Value::One(one) => (0u8, one.pack()).hash(&mut name),
            Value::Range(range) => (1u8, range).hash(&mut name),
            Value::LeftOut => 2u8.hash(&mut name),
            Value::Block(block) => {
                (3u8, block.rows, block.columns).hash(&mut name);
                for one in &block.values {
                    one.pack().hash(&mut name);
                }
            }
            Value::Lambda(_) => return None,
        }
    }
    Some(name.finish())
}
fn words_in(nodes: &[Node], top: u32) -> Rc<[u32]> {
    let (mut read, mut own, mut open) = (HashSet::new(), HashSet::new(), vec![top]);
    while let Some(at) = open.pop() {
        match &nodes[at as usize] {
            Node::Value(_) | Node::LeftOut | Node::Reference(_) | Node::Array(_) | Node::Again(_) => {}
            Node::Single(of) | Node::Whole(of) => open.push(*of),
            Node::Minus { of, .. } | Node::Percent { of, .. } => open.push(*of),
            Node::Operation { left, right, .. } => open.extend([*left, *right]),
            Node::Call { inputs, .. } | Node::Lent { inputs, .. } => open.extend(inputs.iter()),
            Node::Apply { what, inputs } => {
                open.push(*what);
                open.extend(inputs.iter());
            }
            Node::Let { words, body } => {
                own.extend(words.iter().map(|(slot, _)| *slot));
                open.extend(words.iter().map(|(_, value)| *value));
                open.push(*body);
            }
            Node::Lambda { slots, body, .. } => {
                own.extend(slots.iter().copied());
                open.push(*body);
            }
            Node::Word(slot) => {
                read.insert(*slot);
            }
        }
    }
    let mut outside: Vec<u32> = read.difference(&own).copied().collect();
    outside.sort_unstable();
    outside.into()
}

impl Engine {
    pub fn words_outside(&mut self, frame: &Frame, node: u32) -> Rc<[u32]> {
        self.memory.outside.entry(node).or_insert_with(|| words_in(&frame.shape.nodes, node)).clone()
    }
    fn given_outside(&mut self, frame: &Frame, node: u32) -> Option<Vec<Value>> {
        let outside = self.words_outside(frame, node);
        let words = frame.words.borrow();
        outside.iter().map(|&slot| words.get(slot as usize).cloned().flatten()).collect()
    }
    pub fn once(&mut self, frame: &Frame, node: u32, work: impl FnOnce(&mut Engine) -> Found<Value>) -> Found<Value> {
        if self.depth == 0 {
            return work(self);
        }
        if self.memory.long.contains(&node)
            && let Some(given) = self.given_outside(frame, node)
            && let Some(name) = name_of(node, &given)
        {
            self.spend(given.iter().map(size_of).sum::<usize>() as u32 / 4)?;
            let known = self.memory.known.get(&name).into_iter().flatten();
            for one in known {
                if one.node == node && one.given.iter().zip(&given).all(|(a, b)| same(a, b)) {
                    return Ok(one.value.clone());
                }
            }
        }
        let before = self.spent();
        let value = work(self)?;
        if self.spent() - before > WORTH_KNOWING {
            self.keep_known(frame, node, &value);
        }
        Ok(value)
    }
    fn keep_known(&mut self, frame: &Frame, node: u32, value: &Value) {
        let Some(given) = self.given_outside(frame, node) else { return };
        let Some(name) = name_of(node, &given) else { return };
        let size = given.iter().map(size_of).sum::<usize>() + size_of(value);
        if matches!(value, Value::Lambda(_)) || size > MOST_KNOWN {
            return;
        }
        let memory = &mut self.memory;
        if memory.size + size > MOST_KNOWN {
            memory.known.clear();
            memory.size = 0;
        }
        memory.size += size;
        memory.long.insert(node);
        memory.known.entry(name).or_default().push(Known { node, given, value: value.clone() });
    }
}
