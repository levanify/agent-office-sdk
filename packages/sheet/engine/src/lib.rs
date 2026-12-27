mod ahead;
mod angles;
mod annuity;
mod calm;
mod change;
mod dates;
mod decimals;
mod engine;
mod flows;
mod formats;
mod formula;
mod functions;
mod graph;
mod grouping;
mod inputs;
mod judge;
mod lambdas;
mod later;
mod lent;
mod lines;
mod lists;
mod lookups;
mod maths;
mod memory;
mod places;
mod program;
mod quiet;
mod reshape;
mod rounds;
mod samples;
mod scalar;
mod searches;
mod shown;
mod specs;
mod steps;
mod store;
mod texts;
mod together;
mod totals;
mod wording;
mod words;
mod workdays;

use rounds::{Rounds, Solved};
use std::cell::RefCell;
use std::rc::Rc;

use engine::{Answer, Engine, Next};
use functions::Function;
use lists::Size;
use program::Shape;
use scalar::{Range, Scalar};
use store::{NOWHERE, STEP, THEIRS, UNSURE};

#[link(wasm_import_module = "host")]
unsafe extern "C" {
    fn work_out(sheet: u32, row: u32, column: u32) -> i32;
    fn go_round(count: usize) -> i32;
    fn circle_stands(count: usize);
    fn circle_solved(count: usize, rounds: u32, residual: f64);
}
const NEEDED: i32 = 8;

thread_local! {
    static ROOM: RefCell<Vec<u64>> = const { RefCell::new(Vec::new()) };
}
pub fn room(words: usize) -> *mut u64 {
    ROOM.with(|room| {
        let mut room = room.borrow_mut();
        if room.len() < words {
            room.resize(words, 0);
        }
        room.as_mut_ptr()
    })
}

#[unsafe(no_mangle)]
pub extern "C" fn room_for(bytes: usize) -> *mut u64 {
    room(bytes.div_ceil(8))
}
#[unsafe(no_mangle)]
pub extern "C" fn open(date1904: i32, legacy_text: i32) -> *mut Engine {
    let mut engine = Engine::default();
    engine.date1904 = date1904 != 0;
    engine.legacy_text = legacy_text != 0;
    Box::into_raw(Box::new(engine))
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn close(engine: *mut Engine) {
    drop(unsafe { Box::from_raw(engine) });
}
unsafe fn text_from<'a>(length: usize) -> &'a str {
    let bytes = unsafe { std::slice::from_raw_parts(room(0) as *const u8, length) };
    std::str::from_utf8(bytes).unwrap_or("")
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn function_number(length: usize) -> i32 {
    Function::numbered(unsafe { text_from(length) })
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn word(engine: *mut Engine, length: usize) -> u32 {
    let text = unsafe { text_from(length) }.to_owned();
    unsafe { &mut *engine }.words.of(&text)
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn add_shape(engine: *mut Engine, count: usize) -> i32 {
    let engine = unsafe { &mut *engine };
    let code = unsafe { std::slice::from_raw_parts(room(0) as *const i32, count) };
    let shape = Shape::read(code);
    let ours = shape.ours;
    engine.shapes.push(Rc::new(shape));
    ours as i32
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn put_cells(engine: *mut Engine, sheet: u32, count: usize) {
    let engine = unsafe { &mut *engine };
    let cells = unsafe { std::slice::from_raw_parts(room(0), count * 3) };
    for cell in cells.chunks_exact(3) {
        let (row, column) = (cell[0] as u32, (cell[0] >> 32) as u32);
        let (tag, shape) = (cell[1] as u8, (cell[1] >> 32) as u32);
        let id = engine.store.make(sheet, row, column);
        engine.store.set_value(id, Scalar::unpack(tag, cell[2]));
        if shape != NOWHERE {
            engine.put_formula(id, shape);
        }
    }
}
unsafe fn solve(engine: *mut Engine) {
    let mut members = std::mem::take(&mut unsafe { &mut *engine }.circle);
    if members.is_empty() {
        return;
    }
    if unsafe { &*engine }.change.is_open {
        unsafe { &mut *engine }.values_before(&members);
        unsafe { &*engine }.first_reached(&mut members);
    }
    let count = give(&places(unsafe { &*engine }, &members));
    if unsafe { &mut *engine }.circle_stands_still(&members) {
        unsafe { circle_stands(count) };
        return;
    }
    if let Some(residual) = unsafe { &mut *engine }.stays_calm(&members) {
        unsafe { &mut *engine }.solved(&members, true);
        unsafe { circle_solved(count, 1, residual) };
        return;
    }
    match unsafe { &mut *engine }.go_rounds(&mut members) {
        Rounds::Solved(Solved { rounds, residual }) => {
            let count = give(&places(unsafe { &*engine }, &members));
            unsafe { &mut *engine }.solved(&members, true);
            unsafe { &mut *engine }.note_circle(&members);
            unsafe { circle_solved(count, rounds, residual) };
            return;
        }
        Rounds::Waits => {
            if unsafe { &mut *engine }.goes_round_again(&members) {
                return;
            }
        }
        Rounds::NotOurs => {}
    }
    let count = give(&places(unsafe { &*engine }, &members));
    unsafe { &mut *engine }.hold(&members, true);
    let found = unsafe { go_round(count) };
    let engine = unsafe { &mut *engine };
    engine.hold(&members, false);
    if found == 2 && engine.goes_round_again(&members) {
        return;
    }
    engine.solved(&members, found == 1);
    if engine.change.is_open {
        engine.note_circle(&members);
    }
}
fn places(engine: &Engine, ids: &[u32]) -> Vec<u64> {
    let mut found = Vec::with_capacity(ids.len());
    for &id in ids {
        let (sheet, row, column) = engine.store.place(id);
        found.push(packed(sheet, row, column));
    }
    found
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn give_at(engine: *mut Engine, sheet: u32, row: u32, column: u32, tag: u32) {
    let bits = unsafe { *room(1) };
    let store = &mut unsafe { &mut *engine }.store;
    let id = store.id(sheet, row, column);
    if id != NOWHERE {
        store.set_value(id, Scalar::unpack(tag as u8, bits));
    }
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn tell_block(engine: *mut Engine, rows: u32, columns: u32) {
    let count = (rows * columns) as usize;
    let cells = unsafe { std::slice::from_raw_parts(room(0), count * 2) };
    let values = cells.chunks_exact(2).map(|cell| Scalar::unpack(cell[0] as u8, cell[1])).collect();
    unsafe { &mut *engine }.told_block = Some((rows, columns, values));
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn spread_at(engine: *mut Engine, sheet: u32, row: u32, column: u32) {
    let engine = unsafe { &mut *engine };
    engine.spread_told(engine.store.id(sheet, row, column));
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn is_owned(
    engine: *mut Engine,
    sheet: u32,
    row: u32,
    column: u32,
    owner_row: u32,
    owner_column: u32,
) -> i32 {
    let engine = unsafe { &*engine };
    let wanted = engine.store.id(sheet, owner_row, owner_column);
    (wanted != NOWHERE && engine.owner(engine.store.id(sheet, row, column)) == Some(wanted)) as i32
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn run(engine: *mut Engine, most: u32) -> i32 {
    for _ in 0..most {
        match unsafe { &mut *engine }.next() {
            Next::Finished => return 0,
            Next::Worked => {}
            Next::Ask(id) => {
                let (sheet, row, column) = unsafe { &*engine }.store.place(id);
                let answer = match unsafe { work_out(sheet, row, column) } {
                    0 => Answer::Settled,
                    1 => Answer::Waits,
                    3 => Answer::Later,
                    4 => Answer::Grown,
                    _ => Answer::Unsettled,
                };
                unsafe { &mut *engine }.answered(id, answer);
            }
        }
        unsafe { solve(engine) };
    }
    1
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn tell(engine: *mut Engine, tag: u32) {
    let bits = unsafe { *room(1) };
    unsafe { &mut *engine }.told = Scalar::unpack(tag as u8, bits);
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn look_at(engine: *mut Engine, sheet: u32, row: u32, column: u32) -> i32 {
    let engine = unsafe { &mut *engine };
    let id = engine.store.id(sheet, row, column);
    match engine.look_calmly(id) {
        Ok(value) => {
            let (tag, bits) = value.pack();
            unsafe { *room(1) = bits };
            tag as i32
        }
        Err(_) => NEEDED,
    }
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn gather(
    engine: *mut Engine,
    sheet: u32,
    from_row: u32,
    from_column: u32,
    to_row: u32,
    to_column: u32,
) -> i32 {
    let range = Range { sheet, from_row, from_column, to_row, to_column };
    match unsafe { &mut *engine }.gather(&range) {
        Err(_) => NEEDED,
        Ok(is_unsure) => is_unsure as i32,
    }
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn peek(engine: *mut Engine, sheet: u32, row: u32, column: u32) -> i32 {
    let store = &unsafe { &*engine }.store;
    let id = store.id(sheet, row, column);
    let (tag, bits) = if id == NOWHERE { (0, 0) } else { store.value(id).pack() };
    unsafe { *room(1) = bits };
    tag as i32
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn settled(engine: *mut Engine, sheet: u32, row: u32, column: u32) -> i32 {
    let store = &unsafe { &*engine }.store;
    let id = store.id(sheet, row, column);
    (id == NOWHERE || store.marks(id) & (STEP | UNSURE) == 0) as i32
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn last_order(engine: *mut Engine) -> u32 {
    unsafe { &*engine }.order
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn order_at(engine: *mut Engine, sheet: u32, row: u32, column: u32) -> u32 {
    let store = &unsafe { &*engine }.store;
    match store.id(sheet, row, column) {
        NOWHERE => 0,
        id => store.order(id),
    }
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn put_awake(engine: *mut Engine, sheet: u32, row: u32, column: u32, tag: u32, what: u32) {
    let (bits, engine) = (unsafe { *room(1) }, unsafe { &mut *engine });
    let (placed, how) = (what >> 4, what & 15);
    let id = engine.store.make(sheet, row, column);
    engine.store.set_value(id, Scalar::unpack(tag as u8, bits));
    let has_shape = engine.store.shape(id) != NOWHERE;
    let calculates = how & 1 != 0;
    if how & 8 != 0 {
        let is_new = engine.store.shape(id) != placed;
        engine.put_shape(id, placed);
        engine.store.clear_mark(id, THEIRS);
        if is_new && engine.shapes[placed as usize].shown {
            engine.stretch_to(id);
        } else if is_new && let Some(graph) = &mut engine.graph {
            graph.add(&engine.shapes, (sheet, row, column), placed);
        }
    } else if calculates != has_shape || how & 4 != 0 {
        engine.put_shape(id, if calculates { placed } else { NOWHERE });
        engine.store.add_mark(id, THEIRS);
    }
    if how & 2 != 0 { engine.store.add_mark(id, UNSURE) } else { engine.store.clear_mark(id, UNSURE) }
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn ask_where_covered(
    engine: *mut Engine,
    sheet: u32,
    from_row: u32,
    from_column: u32,
    to_row: u32,
    to_column: u32,
) {
    unsafe { &mut *engine }.ask_where_covered(&Range { sheet, from_row, from_column, to_row, to_column });
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn list_at(engine: *mut Engine, sheet: u32, row: u32, column: u32) -> u32 {
    let engine = unsafe { &*engine };
    let list = engine.list_at(engine.store.id(sheet, row, column));
    list.map_or(0, |list| {
        let into = room(2);
        unsafe {
            *into = list.columns as u64 | (list.write as u64) << 32;
            *into.add(1) = engine.lists.undone as u64;
        }
        list.rows
    })
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn forget_list(engine: *mut Engine, sheet: u32, row: u32, column: u32) {
    let engine = unsafe { &mut *engine };
    engine.forget_list(engine.store.id(sheet, row, column));
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn note_list(engine: *mut Engine, sheet: u32, row: u32, column: u32, rows: u32, columns: u32) {
    let engine = unsafe { &mut *engine };
    let size = if rows == 0 { Size::Moving } else { Size::Known(rows, columns) };
    engine.set_size(engine.store.id(sheet, row, column), Some(size));
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn work_needs(engine: *mut Engine) -> i32 {
    unsafe { &mut *engine }.work_needs() as i32
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn was_reached(engine: *mut Engine, sheet: u32, row: u32, column: u32) -> i32 {
    let engine = unsafe { &mut *engine };
    engine.was_reached(engine.store.id(sheet, row, column)) as i32
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn begin_change(engine: *mut Engine, most_rounds: u32, enough: f64) {
    unsafe { &mut *engine }.begin_change(most_rounds, enough);
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn calm_loops(engine: *mut Engine, enough: f64) {
    unsafe { &mut *engine }.calm.enough = enough;
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn touch(engine: *mut Engine, sheet: u32, row: u32, column: u32) {
    unsafe { &mut *engine }.touch(sheet, row, column);
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn only_wanted(engine: *mut Engine) {
    unsafe { &mut *engine }.only_wanted();
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn want(engine: *mut Engine, sheet: u32, row: u32, column: u32) {
    let engine = unsafe { &mut *engine };
    engine.want(engine.store.id(sheet, row, column));
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn next_round(engine: *mut Engine) {
    unsafe { &mut *engine }.next_round();
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn reshape(engine: *mut Engine, sheet: u32, row: u32, column: u32, tag: u32, shape: u32) {
    let (bits, engine) = (unsafe { *room(1) }, unsafe { &mut *engine });
    let id = engine.store.make(sheet, row, column);
    engine.reshape(id, shape, Scalar::unpack(tag as u8, bits));
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn note_changed(engine: *mut Engine, sheet: u32, row: u32, column: u32) {
    let engine = unsafe { &mut *engine };
    engine.note_changed(engine.store.id(sheet, row, column));
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn touch_reader(
    engine: *mut Engine,
    sheet: u32,
    row: u32,
    column: u32,
    on: u32,
    from_row: u32,
    from_column: u32,
    to_row: u32,
    to_column: u32,
) {
    let range = Range { sheet: on, from_row, from_column, to_row, to_column };
    unsafe { &mut *engine }.touch_reader(sheet, row, column, range);
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn reach(engine: *mut Engine, most: u32) -> i32 {
    unsafe { &mut *engine }.reach(most as usize) as i32
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn is_touched(
    engine: *mut Engine,
    sheet: u32,
    from_row: u32,
    from_column: u32,
    to_row: u32,
    to_column: u32,
) -> i32 {
    unsafe { &*engine }.is_touched(&Range { sheet, from_row, from_column, to_row, to_column }) as i32
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn grew_unsure(engine: *mut Engine) -> i32 {
    unsafe { &*engine }.grew_unsure() as i32
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn changed(engine: *mut Engine) -> usize {
    give(&unsafe { &*engine }.changed())
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn end_change(engine: *mut Engine, keep: i32) -> usize {
    unsafe { &mut *engine }.end_change(keep != 0)
}
fn give(list: &[u64]) -> usize {
    let into = room(list.len());
    unsafe { std::ptr::copy_nonoverlapping(list.as_ptr(), into, list.len()) };
    list.len()
}
fn packed(sheet: u32, row: u32, column: u32) -> u64 {
    ((sheet as u64) << 48) | ((column as u64) << 32) | row as u64
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn dependents(engine: *mut Engine, sheet: u32, row: u32, column: u32, most: u32) -> usize {
    let mut found = Vec::new();
    unsafe { &mut *engine }.dependents(sheet, row, column, |sheet, row, column| {
        found.push(packed(sheet, row, column));
        found.len() < most as usize
    });
    give(&found)
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn listed(engine: *mut Engine, what: i32) -> usize {
    let engine = unsafe { &*engine };
    let list = match what {
        0 => &engine.differing,
        1 => &engine.unsure,
        2 => &engine.later.heads,
        _ => &engine.later.carried,
    };
    give(&places(engine, list))
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn of_shapes(engine: *mut Engine, count: usize) -> usize {
    let wanted = unsafe { std::slice::from_raw_parts(room(0) as *const u32, count) }.to_vec();
    let engine = unsafe { &*engine };
    let mut is_wanted = vec![false; engine.shapes.len()];
    for shape in wanted {
        is_wanted[shape as usize] = true;
    }
    let mut found = Vec::new();
    for (number, tile) in engine.store.tiles.iter().enumerate() {
        let Some(shapes) = &tile.shapes else { continue };
        for (at, &shape) in shapes.iter().enumerate() {
            if shape != NOWHERE && is_wanted[shape as usize] {
                let (sheet, row, column) = engine.store.place(((number as u32) << 8) | at as u32);
                found.push(packed(sheet, row, column));
            }
        }
    }
    give(&found)
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn put_off_lists(engine: *mut Engine, is_on: i32) {
    let engine = unsafe { &mut *engine };
    engine.later.is_on = is_on != 0;
    if is_on == 0 {
        engine.carry_over();
    }
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn take_up_carried(engine: *mut Engine) {
    unsafe { &mut *engine }.take_up_carried();
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn is_carried(engine: *mut Engine, sheet: u32, row: u32, column: u32) -> i32 {
    let engine = unsafe { &*engine };
    engine.later.is_carried(engine.store.id(sheet, row, column)) as i32
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn offered(engine: *mut Engine, sheet: u32, row: u32, column: u32) -> u32 {
    let engine = unsafe { &mut *engine };
    let Some(block) = engine.offered(engine.store.id(sheet, row, column)) else { return 0 };
    let words = block.values.len() * 2 + 1;
    let cells = unsafe { std::slice::from_raw_parts_mut(room(words), words) };
    cells[0] = block.columns as u64;
    for (cell, value) in cells[1..].chunks_exact_mut(2).zip(&block.values) {
        let (tag, bits) = value.pack();
        (cell[0], cell[1]) = (tag as u64, bits);
    }
    block.rows
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn drop_carried(engine: *mut Engine) {
    unsafe { &mut *engine }.later.drop_carried();
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn is_later(engine: *mut Engine, sheet: u32, row: u32, column: u32) -> i32 {
    let engine = unsafe { &*engine };
    engine.later.has(engine.store.id(sheet, row, column)) as i32
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn later_reads(engine: *mut Engine) -> u32 {
    unsafe { &*engine }.later.reads
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn later_count(engine: *mut Engine) -> usize {
    unsafe { &*engine }.later.count()
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn word_at(engine: *mut Engine, id: u32) -> usize {
    let text = unsafe { &*engine }.words.at(id);
    let into = room(text.len().div_ceil(8)) as *mut u8;
    unsafe { std::ptr::copy_nonoverlapping(text.as_ptr(), into, text.len()) };
    text.len()
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn settle(engine: *mut Engine) {
    let engine = unsafe { &mut *engine };
    engine.lines.clear();
    engine.steps.clear();
}
#[unsafe(no_mangle)]
pub unsafe extern "C" fn size_of(engine: *mut Engine, what: i32) -> usize {
    let engine = unsafe { &mut *engine };
    match what {
        0 => engine.sizes().0,
        1 => engine.sizes().1,
        2 => engine.differing.len(),
        3 => engine.unsure.len(),
        _ => engine.store.tiles.len(),
    }
}
