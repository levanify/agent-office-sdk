use std::rc::Rc;

use crate::functions::Function;
use crate::inputs::Kind;
use crate::lent::Lent;
use crate::scalar::{Block, Failure, Scalar};

pub const MOST_NESTED: u32 = 300;
const UNREAD: u32 = u32::MAX;
pub const MOST_ROWS: i64 = 1_048_576;
pub const MOST_COLUMNS: i64 = 16_384;

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum By {
    Add,
    Subtract,
    Multiply,
    Divide,
    Power,
    Join,
    Equal,
    Unequal,
    Less,
    More,
    AtMost,
    AtLeast,
}
const OPERATORS: [By; 12] = [
    By::Add,
    By::Subtract,
    By::Multiply,
    By::Divide,
    By::Power,
    By::Join,
    By::Equal,
    By::Unequal,
    By::Less,
    By::More,
    By::AtMost,
    By::AtLeast,
];

pub struct Reference {
    pub sheet: i32,
    pub fixed: u32,
    pub from_row: i32,
    pub from_column: i32,
    pub to_row: i32,
    pub to_column: i32,
}

pub enum Node {
    Value(Scalar),
    LeftOut,
    Reference(u32),
    Array(Rc<Block>),
    Single(u32),
    Minus { of: u32, arrays: bool },
    Percent { of: u32, arrays: bool },
    Operation { by: By, last: bool, left: u32, right: u32, arrays: bool },
    Call { function: Function, inputs: Box<[u32]>, arrays: bool, twin: Option<Box<Lent>> },
    Lent { lent: Box<Lent>, inputs: Box<[u32]>, arrays: bool },
    Let { words: Box<[(u32, u32)]>, body: u32 },
    Word(u32),
    Lambda { slots: Box<[u32]>, least: usize, body: u32 },
    Apply { what: u32, inputs: Box<[u32]> },
    Whole(u32),
    Again(u32),
}

#[derive(Default)]
pub struct Shape {
    pub named: Vec<u32>,
    pub nodes: Vec<Node>,
    pub top: u32,
    pub references: Vec<Reference>,
    pub ours: bool,
    pub arrays: bool,
    pub shown: bool,
    pub plain: bool,
}

pub struct Reader<'a> {
    code: &'a [i32],
    at: usize,
    nodes: Vec<Node>,
    depth: u32,
    is_gathered: bool,
    named: Vec<u32>,
    asked_again: Vec<u32>,
}

impl<'a> Reader<'a> {
    fn next(&mut self) -> Option<i32> {
        let found = self.code.get(self.at).copied();
        self.at += 1;
        found
    }
    fn count(&mut self) -> Option<usize> {
        self.next().and_then(|n| usize::try_from(n).ok())
    }
    fn add(&mut self, node: Node) -> Option<u32> {
        self.nodes.push(node);
        Some(self.nodes.len() as u32 - 1)
    }
    fn scalar(&mut self) -> Option<Scalar> {
        Some(match self.next()? {
            0 => Scalar::Null,
            1 => {
                let (low, high) = (self.next()? as u32, self.next()? as u32);
                Scalar::Number(f64::from_bits(((high as u64) << 32) | low as u64))
            }
            2 => Scalar::Truth(self.next()? != 0),
            3 => Scalar::Text(self.next()? as u32),
            4 => Scalar::Failure(Failure::from_code(self.next()? as u8)),
            _ => return None,
        })
    }
    fn lent(&mut self) -> Option<Lent> {
        let number = self.next()? as u32;
        let gives_list = self.next()? != 0;
        let count = self.count()?;
        let slots = (0..count).map(|_| self.next().and_then(Lent::slot)).collect::<Option<Vec<_>>>()?;
        Some(Lent { number, gives_list, slots: slots.into() })
    }
    fn node(&mut self, arrays: bool) -> Option<u32> {
        if self.depth == MOST_NESTED {
            return None;
        }
        self.depth += 1;
        let is_gathered = std::mem::take(&mut self.is_gathered);
        let found = self.inner(arrays, is_gathered);
        self.depth -= 1;
        found
    }
    fn inner(&mut self, arrays: bool, is_gathered: bool) -> Option<u32> {
        match self.next()? {
            0 => {
                let value = self.scalar()?;
                self.add(Node::Value(value))
            }
            1 => self.add(Node::LeftOut),
            2 => {
                let at = self.next()? as u32;
                self.add(Node::Reference(at))
            }
            3 => {
                let of = self.node(arrays)?;
                self.add(Node::Minus { of, arrays })
            }
            4 => {
                let of = self.node(arrays)?;
                self.add(Node::Percent { of, arrays })
            }
            5 => {
                let by = *OPERATORS.get(self.count()?)?;
                let last = self.next()? != 0;
                let left = self.node(arrays)?;
                let right = self.node(arrays)?;
                self.add(Node::Operation { by, last, left, right, arrays })
            }
            6 => {
                let function = Function::from_number(self.next()?)?;
                let count = self.count()?;
                let may_list = arrays || is_gathered && function.cuts_lists() || !function.makes_lists();
                if !function.fits(count) || !may_list {
                    return None;
                }
                let mut inputs = Vec::with_capacity(count);
                for at in 0..count {
                    self.is_gathered = function.takes(at) == Kind::Values;
                    inputs.push(self.node(arrays || function.takes_array(at))?);
                }
                self.add(Node::Call { function, inputs: inputs.into(), arrays, twin: None })
            }
            7 => {
                let (rows, columns) = (self.count()?, self.count()?);
                if !arrays {
                    return None;
                }
                let mut values = Vec::with_capacity(rows * columns);
                for _ in 0..rows * columns {
                    values.push(self.scalar()?);
                }
                self.add(Node::Array(Rc::new(Block { rows: rows as u32, columns: columns as u32, values })))
            }
            8 => {
                let of = self.node(false)?;
                self.add(Node::Single(of))
            }
            9 => {
                let count = self.count()?;
                let mut words = Vec::with_capacity(count);
                for _ in 0..count {
                    let slot = self.next()? as u32;
                    words.push((slot, self.node(arrays)?));
                }
                let body = self.node(arrays)?;
                self.add(Node::Let { words: words.into(), body })
            }
            10 => {
                let slot = self.next()? as u32;
                self.add(Node::Word(slot))
            }
            11 => {
                let number = self.count()?;
                if number != self.named.len() {
                    return None;
                }
                self.named.push(UNREAD);
                let at = self.node(true)?;
                let is_function = matches!(self.nodes.get(at as usize), Some(Node::Lambda { .. }));
                if !is_function && self.asked_again.contains(&(number as u32)) {
                    return None;
                }
                self.named[number] = at;
                Some(at)
            }
            17 => {
                let number = self.next()? as u32;
                if self.named.get(number as usize) != Some(&UNREAD) {
                    return None;
                }
                self.asked_again.push(number);
                self.add(Node::Again(number))
            }
            12 => {
                let (least, count) = (self.count()?, self.count()?);
                let mut slots = Vec::with_capacity(count);
                for _ in 0..count {
                    slots.push(self.next()? as u32);
                }
                let body = self.node(true)?;
                self.add(Node::Lambda { slots: slots.into(), least, body })
            }
            15 => {
                let lent = self.lent()?;
                if !arrays && lent.gives_list {
                    return None;
                }
                let mut inputs = Vec::with_capacity(lent.slots.len());
                for slot in &lent.slots {
                    inputs.push(self.node(arrays || matches!(slot.kind, Kind::Array | Kind::Arrays))?);
                }
                self.add(Node::Lent { lent: Box::new(lent), inputs: inputs.into(), arrays })
            }
            16 => {
                let lent = self.lent()?;
                let at = {
                    self.is_gathered = is_gathered;
                    self.node(arrays)?
                };
                if let Some(Node::Call { twin, .. }) = self.nodes.last_mut() {
                    *twin = Some(Box::new(lent));
                }
                Some(at)
            }
            14 => {
                let of = self.node(arrays)?;
                self.add(Node::Whole(of))
            }
            13 => {
                let what = self.node(arrays)?;
                let count = self.count()?;
                let mut inputs = Vec::with_capacity(count);
                for _ in 0..count {
                    inputs.push(self.node(arrays)?);
                }
                self.add(Node::Apply { what, inputs: inputs.into() })
            }
            _ => None,
        }
    }
}

impl Shape {
    pub fn read(code: &[i32]) -> Self {
        let mut reader = Reader {
            code,
            at: 0,
            depth: 0,
            is_gathered: false,
            nodes: Vec::new(),
            named: Vec::new(),
            asked_again: Vec::new(),
        };
        let (Some(kind), Some(count)) = (reader.next(), reader.count()) else {
            return Shape::default();
        };
        let (plain, arrays, shown) = (kind == 0, kind == 1, kind == 2);
        let mut references = Vec::with_capacity(count);
        for _ in 0..count {
            let mut field = || reader.next().unwrap_or(0);
            references.push(Reference {
                sheet: field(),
                fixed: field() as u32,
                from_row: field(),
                from_column: field(),
                to_row: field(),
                to_column: field(),
            });
        }
        if shown {
            return Shape { references, ours: true, shown, ..Shape::default() };
        }
        match reader.node(arrays) {
            Some(top) if reader.at == code.len() => {
                Shape { nodes: reader.nodes, named: reader.named, top, references, ours: true, arrays, shown, plain }
            }
            _ => Shape { references, arrays, plain, ..Shape::default() },
        }
    }
}
