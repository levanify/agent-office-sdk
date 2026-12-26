use std::cell::RefCell;
use std::collections::HashMap;

const MOST_COMPARED: usize = 200_000;

#[link(wasm_import_module = "host")]
unsafe extern "C" {
    fn number_in(text: *const u8, length: usize) -> f64;
    fn compare_text(a: *const u8, a_length: usize, b: *const u8, b_length: usize) -> i32;
    fn same_words(a: *const u8, a_length: usize, b: *const u8, b_length: usize) -> i32;
    fn text_of(number: f64, into: *mut u8) -> usize;
}

#[derive(Default)]
pub struct Words {
    all: Vec<Box<str>>,
    known: HashMap<Box<str>, u32>,
    numbers: HashMap<u32, f64>,
    folds: RefCell<HashMap<u32, u32>>,
    folded: RefCell<HashMap<Box<str>, u32>>,
    compared: RefCell<HashMap<(u32, u32), i32>>,
}

impl Words {
    pub fn of(&mut self, text: &str) -> u32 {
        if let Some(&id) = self.known.get(text) {
            return id;
        }
        let id = self.all.len() as u32;
        self.all.push(text.into());
        self.known.insert(text.into(), id);
        id
    }
    pub fn at(&self, id: u32) -> &str {
        &self.all[id as usize]
    }
    pub fn number(&mut self, id: u32) -> Option<f64> {
        let all = &self.all;
        let found = *self.numbers.entry(id).or_insert_with(|| {
            let text = &all[id as usize];
            unsafe { number_in(text.as_ptr(), text.len()) }
        });
        if found.is_nan() { None } else { Some(found) }
    }
    pub fn fold(&self, id: u32) -> u32 {
        *self.folds.borrow_mut().entry(id).or_insert_with(|| {
            let fold = self.at(id).to_lowercase().into_boxed_str();
            let mut folded = self.folded.borrow_mut();
            let next = folded.len() as u32;
            *folded.entry(fold).or_insert(next)
        })
    }
    pub fn reads_as_number(text: &str) -> Option<f64> {
        let found = unsafe { number_in(text.as_ptr(), text.len()) };
        if found.is_nan() { None } else { Some(found) }
    }
    pub fn same(&self, a: u32, b: u32) -> bool {
        a == b || same_text(self.at(a), self.at(b))
    }
    pub fn compare(&self, a: u32, b: u32) -> i32 {
        if a == b {
            return 0;
        }
        let mut compared = self.compared.borrow_mut();
        if compared.len() > MOST_COMPARED {
            compared.clear();
        }
        *compared.entry((a, b)).or_insert_with(|| {
            let (a, b) = (self.at(a), self.at(b));
            if same_text(a, b) { 0 } else { unsafe { compare_text(a.as_ptr(), a.len(), b.as_ptr(), b.len()) } }
        })
    }
    pub fn of_number(&mut self, n: f64) -> u32 {
        if n.trunc() == n && n.abs() < 1e15 {
            return self.of(&format!("{}", n as i64));
        }
        let mut room = [0u8; 64];
        let length = unsafe { text_of(n, room.as_mut_ptr()) };
        let text = std::str::from_utf8(&room[..length]).unwrap_or("").to_owned();
        self.of(&text)
    }
}

pub fn same_text(a: &str, b: &str) -> bool {
    if a.is_ascii() && b.is_ascii() {
        return a.eq_ignore_ascii_case(b);
    }
    a == b || unsafe { same_words(a.as_ptr(), a.len(), b.as_ptr(), b.len()) != 0 }
}
