use std::rc::Rc;

pub const NULL: u8 = 0;
pub const NUMBER: u8 = 1;
pub const TRUTH: u8 = 2;
pub const TEXT: u8 = 3;
pub const FAILURE: u8 = 4;

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
#[repr(u8)]
pub enum Failure {
    Null = 0,
    Zero = 1,
    Value = 2,
    Reference = 3,
    Name = 4,
    Number = 5,
    Missing = 6,
    Other(u8),
}

impl Failure {
    pub const SPILLED: Failure = Failure::Other(8);
    pub const CALCULATION: Failure = Failure::Other(9);
    pub fn code(self) -> u8 {
        match self {
            Failure::Null => 0,
            Failure::Zero => 1,
            Failure::Value => 2,
            Failure::Reference => 3,
            Failure::Name => 4,
            Failure::Number => 5,
            Failure::Missing => 6,
            Failure::Other(code) => code,
        }
    }
    pub fn from_code(code: u8) -> Self {
        match code {
            0 => Failure::Null,
            1 => Failure::Zero,
            2 => Failure::Value,
            3 => Failure::Reference,
            4 => Failure::Name,
            5 => Failure::Number,
            6 => Failure::Missing,
            other => Failure::Other(other),
        }
    }
}

#[derive(Clone, Copy, PartialEq, Debug, Default)]
pub enum Scalar {
    #[default]
    Null,
    Number(f64),
    Truth(bool),
    Text(u32),
    Failure(Failure),
}

impl Scalar {
    pub fn pack(self) -> (u8, u64) {
        match self {
            Scalar::Null => (NULL, 0),
            Scalar::Number(n) => (NUMBER, n.to_bits()),
            Scalar::Truth(b) => (TRUTH, b as u64),
            Scalar::Text(id) => (TEXT, id as u64),
            Scalar::Failure(f) => (FAILURE, f.code() as u64),
        }
    }
    pub fn unpack(tag: u8, bits: u64) -> Self {
        match tag {
            NUMBER => Scalar::Number(f64::from_bits(bits)),
            TRUTH => Scalar::Truth(bits != 0),
            TEXT => Scalar::Text(bits as u32),
            FAILURE => Scalar::Failure(Failure::from_code(bits as u8)),
            _ => Scalar::Null,
        }
    }
    pub fn finite(self) -> Self {
        match self {
            Scalar::Number(n) if !n.is_finite() => Scalar::Failure(Failure::Number),
            other => other,
        }
    }
}

#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct Range {
    pub sheet: u32,
    pub from_row: u32,
    pub from_column: u32,
    pub to_row: u32,
    pub to_column: u32,
}

impl Range {
    pub fn rows(&self) -> u32 {
        self.to_row - self.from_row + 1
    }
    pub fn columns(&self) -> u32 {
        self.to_column - self.from_column + 1
    }
    pub fn single(&self) -> bool {
        self.from_row == self.to_row && self.from_column == self.to_column
    }
    pub fn one(sheet: u32, row: u32, column: u32) -> Self {
        Range { sheet, from_row: row, from_column: column, to_row: row, to_column: column }
    }
}

pub struct Block {
    pub rows: u32,
    pub columns: u32,
    pub values: Vec<Scalar>,
}

impl Block {
    pub fn at(&self, row: u32, column: u32) -> Scalar {
        self.values[(row * self.columns + column) as usize]
    }
}

pub struct Lambda {
    pub slots: Box<[u32]>,
    pub least: usize,
    pub body: u32,
    pub words: Vec<Option<Value>>,
}
#[derive(Clone)]
pub enum Value {
    One(Scalar),
    Range(Range),
    Block(Rc<Block>),
    Lambda(Rc<Lambda>),
    LeftOut,
}

impl Value {
    pub fn block(rows: u32, columns: u32, values: Vec<Scalar>) -> Self {
        Value::Block(Rc::new(Block { rows, columns, values }))
    }
    pub fn holds_one(&self) -> bool {
        matches!(self, Value::Block(block) if block.rows == 1 && block.columns == 1)
    }
    pub fn failure(f: Failure) -> Self {
        Value::One(Scalar::Failure(f))
    }
    pub fn number(n: f64) -> Self {
        Value::One(Scalar::Number(n))
    }
    pub fn many(&self) -> bool {
        match self {
            Value::Block(_) => true,
            Value::Range(range) => !range.single(),
            _ => false,
        }
    }
}

pub enum Stop {
    Need,
    Later,
    Many,
    Instead,
    Late,
    Fail(Failure),
}

pub type Found<T> = Result<T, Stop>;
