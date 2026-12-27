use crate::scalar::{Range, Scalar};

pub const SIDE: u32 = 16;
const SHIFT: u32 = 4;
const CELLS: usize = 256;
pub const NOWHERE: u32 = u32::MAX;

const TAG: u8 = 7;
pub const FORMULA: u8 = 8;
pub const STEP: u8 = 0x30;
pub const DONE: u8 = 0;
pub const WAITING: u8 = 0x10;
pub const WORKING: u8 = 0x20;
pub const JOINED: u8 = 0x30;
pub const UNSURE: u8 = 0x40;
pub const THEIRS: u8 = 0x80;

pub struct Tile {
    pub marks: [u8; CELLS],
    pub bits: [u64; CELLS],
    pub shapes: Option<Box<[u32; CELLS]>>,
    pub orders: Option<Box<[u32; CELLS]>>,
    pub sheet: u32,
    pub row: u32,
    pub column: u32,
}

#[derive(Default)]
pub struct Sheet {
    tiles: Vec<Vec<u32>>,
    pub height: u32,
    pub width: u32,
}

impl Sheet {
    pub fn line(&self, row: u32) -> &[u32] {
        self.tiles.get((row >> SHIFT) as usize).map_or(&[], |line| line.as_slice())
    }
}

#[derive(Default)]
pub struct Store {
    pub tiles: Vec<Box<Tile>>,
    pub sheets: Vec<Sheet>,
}

fn offset(row: u32, column: u32) -> u32 {
    ((row & (SIDE - 1)) << SHIFT) | (column & (SIDE - 1))
}

impl Store {
    pub fn id(&self, sheet: u32, row: u32, column: u32) -> u32 {
        let Some(on) = self.sheets.get(sheet as usize) else {
            return NOWHERE;
        };
        match on.tiles.get((row >> SHIFT) as usize).and_then(|line| line.get((column >> SHIFT) as usize)) {
            Some(&tile) if tile != NOWHERE => (tile << 8) | offset(row, column),
            _ => NOWHERE,
        }
    }
    pub fn place(&self, id: u32) -> (u32, u32, u32) {
        let tile = &self.tiles[(id >> 8) as usize];
        (tile.sheet, tile.row + ((id >> SHIFT) & (SIDE - 1)), tile.column + (id & (SIDE - 1)))
    }
    pub fn make(&mut self, sheet: u32, row: u32, column: u32) -> u32 {
        while self.sheets.len() <= sheet as usize {
            self.sheets.push(Sheet::default());
        }
        let on = &mut self.sheets[sheet as usize];
        on.height = on.height.max(row);
        on.width = on.width.max(column);
        let (down, right) = ((row >> SHIFT) as usize, (column >> SHIFT) as usize);
        while on.tiles.len() <= down {
            on.tiles.push(Vec::new());
        }
        let line = &mut on.tiles[down];
        while line.len() <= right {
            line.push(NOWHERE);
        }
        if line[right] == NOWHERE {
            line[right] = self.tiles.len() as u32;
            self.tiles.push(Box::new(Tile {
                marks: [0; CELLS],
                bits: [0; CELLS],
                shapes: None,
                orders: None,
                sheet,
                row: row & !(SIDE - 1),
                column: column & !(SIDE - 1),
            }));
        }
        (line[right] << 8) | offset(row, column)
    }
    pub fn marks(&self, id: u32) -> u8 {
        self.tiles[(id >> 8) as usize].marks[(id & 255) as usize]
    }
    pub fn step(&self, id: u32) -> u8 {
        self.marks(id) & STEP
    }
    pub fn next_waiting(&self, sheet: u32, row: u32, column: u32) -> Option<u32> {
        let line = self.sheets.get(sheet as usize)?.line(row);
        let start = (row & (SIDE - 1)) << SHIFT;
        for (across, &number) in line.iter().enumerate().skip((column >> SHIFT) as usize) {
            if number == NOWHERE {
                continue;
            }
            let first = if across as u32 == column >> SHIFT { column & (SIDE - 1) } else { 0 };
            let marks = &self.tiles[number as usize].marks;
            for at in start + first..start + SIDE {
                if marks[at as usize] & STEP == WAITING {
                    return Some((number << 8) | at);
                }
            }
        }
        None
    }
    pub fn set_step(&mut self, id: u32, step: u8) {
        let mark = &mut self.tiles[(id >> 8) as usize].marks[(id & 255) as usize];
        *mark = (*mark & !STEP) | step;
    }
    pub fn clear_mark(&mut self, id: u32, mark: u8) {
        self.tiles[(id >> 8) as usize].marks[(id & 255) as usize] &= !mark;
    }
    pub fn add_mark(&mut self, id: u32, mark: u8) {
        self.tiles[(id >> 8) as usize].marks[(id & 255) as usize] |= mark;
    }
    pub fn value(&self, id: u32) -> Scalar {
        let tile = &self.tiles[(id >> 8) as usize];
        let at = (id & 255) as usize;
        Scalar::unpack(tile.marks[at] & TAG, tile.bits[at])
    }
    pub fn set_value(&mut self, id: u32, value: Scalar) {
        let (tag, bits) = value.pack();
        let tile = &mut self.tiles[(id >> 8) as usize];
        let at = (id & 255) as usize;
        tile.marks[at] = (tile.marks[at] & !TAG) | tag;
        tile.bits[at] = bits;
    }
    pub fn shape(&self, id: u32) -> u32 {
        let tile = &self.tiles[(id >> 8) as usize];
        tile.shapes.as_ref().map_or(NOWHERE, |shapes| shapes[(id & 255) as usize])
    }
    pub fn set_shape(&mut self, id: u32, shape: u32) {
        let tile = &mut self.tiles[(id >> 8) as usize];
        let shapes = tile.shapes.get_or_insert_with(|| Box::new([NOWHERE; CELLS]));
        shapes[(id & 255) as usize] = shape;
        let mark = &mut tile.marks[(id & 255) as usize];
        *mark = if shape == NOWHERE { *mark & !FORMULA } else { *mark | FORMULA };
    }
    pub fn order(&self, id: u32) -> u32 {
        let tile = &self.tiles[(id >> 8) as usize];
        tile.orders.as_ref().map_or(0, |orders| orders[(id & 255) as usize])
    }
    pub fn set_order(&mut self, id: u32, order: u32) {
        let tile = &mut self.tiles[(id >> 8) as usize];
        tile.orders.get_or_insert_with(|| Box::new([0; CELLS]))[(id & 255) as usize] = order;
    }
    pub fn extent(&self, range: &Range) -> (u32, u32) {
        if range.single() {
            return (1, 1);
        }
        let (height, width) = self.sheets.get(range.sheet as usize).map_or((0, 0), |on| (on.height, on.width));
        (
            range.rows().min((height + 1).saturating_sub(range.from_row)),
            range.columns().min((width + 1).saturating_sub(range.from_column)),
        )
    }
    pub fn tiles_over(&self, range: &Range) -> impl Iterator<Item = (u32, (u32, u32), (u32, u32))> {
        let range = *range;
        let on = self.sheets.get(range.sheet as usize);
        let last = on.map_or(0, |on| range.to_row.min(on.height)) >> SHIFT;
        (range.from_row >> SHIFT..=last).flat_map(move |down| {
            let line = on.and_then(|on| on.tiles.get(down as usize)).map_or(&[][..], |line| line.as_slice());
            let most = (line.len() as u32).min((range.to_column >> SHIFT) + 1);
            (range.from_column >> SHIFT..most).filter_map(move |across| {
                let number = line[across as usize];
                let within = |from: u32, to: u32, at: u32| {
                    let first = if from >> SHIFT == at { from & (SIDE - 1) } else { 0 };
                    (first, if to >> SHIFT == at { to & (SIDE - 1) } else { SIDE - 1 })
                };
                let (rows, columns) =
                    (within(range.from_row, range.to_row, down), within(range.from_column, range.to_column, across));
                (number != NOWHERE).then_some((number, (rows.0, columns.0), (rows.1, columns.1)))
            })
        })
    }
    pub fn each_filled(&self, range: &Range, mut take: impl FnMut(u32, u8, u64) -> bool) {
        let Some(on) = self.sheets.get(range.sheet as usize) else {
            return;
        };
        let last = range.to_row.min(on.height);
        let mut row = range.from_row;
        while row <= last {
            let Some(line) = on.tiles.get((row >> SHIFT) as usize) else {
                return;
            };
            if line.is_empty() {
                row = (row | (SIDE - 1)) + 1;
                continue;
            }
            let first_tile = range.from_column >> SHIFT;
            let last_tile = (range.to_column >> SHIFT).min(line.len() as u32 - 1);
            for across in first_tile..=last_tile {
                let number = line[across as usize];
                if number == NOWHERE {
                    continue;
                }
                let tile = &self.tiles[number as usize];
                let from = if across == first_tile { range.from_column & (SIDE - 1) } else { 0 };
                let to = if across == range.to_column >> SHIFT { range.to_column & (SIDE - 1) } else { SIDE - 1 };
                let start = (row & (SIDE - 1)) << SHIFT;
                for at in start + from..=start + to {
                    let marks = tile.marks[at as usize];
                    if marks != 0 && !take((number << 8) | at, marks, tile.bits[at as usize]) {
                        return;
                    }
                }
            }
            row += 1;
        }
    }
}

pub fn scalar_of(marks: u8, bits: u64) -> Scalar {
    Scalar::unpack(marks & TAG, bits)
}
