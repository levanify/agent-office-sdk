use crate::engine::Engine;
use crate::maths::leftover;
use crate::program::By;
use crate::scalar::{Failure, Found, Scalar, Stop};
use crate::words::Words;

#[derive(Clone, Copy, Debug)]
pub enum Judge {
    Near(f64),
    Number(By, f64),
    Words { text: u32, turned: bool },
    TextOrder(By, u32),
    Blank,
    Empty,
    Filled,
    Truth(By, bool),
    Failure { failure: Failure, turned: bool },
    Never,
}
const FAILURES: [&str; 15] = [
    "#NULL!",
    "#DIV/0!",
    "#VALUE!",
    "#REF!",
    "#NAME?",
    "#NUM!",
    "#N/A",
    "#GETTING_DATA",
    "#SPILL!",
    "#CALC!",
    "#FIELD!",
    "#BLOCKED!",
    "#UNKNOWN!",
    "#BUSY!",
    "#CONNECT!",
];
fn by_order(by: By, gap: f64) -> bool {
    match by {
        By::Equal => gap == 0.0,
        By::Unequal => gap != 0.0,
        By::Less => gap < 0.0,
        By::More => gap > 0.0,
        By::AtMost => gap <= 0.0,
        _ => gap >= 0.0,
    }
}
pub fn has_wildcard(text: &str) -> bool {
    text.contains(['*', '?', '~'])
}

impl Engine {
    pub fn judge(&mut self, wanted: Scalar) -> Found<Judge> {
        let id = match wanted {
            Scalar::Failure(failure) => {
                return Ok(Judge::Failure { failure, turned: false });
            }
            Scalar::Truth(b) => return Ok(Judge::Truth(By::Equal, b)),
            Scalar::Number(n) => return Ok(Judge::Near(n)),
            Scalar::Null => return Ok(Judge::Near(0.0)),
            Scalar::Text(id) => id,
        };
        let whole = self.words.at(id).to_owned();
        let signs = [
            ("<>", By::Unequal),
            ("<=", By::AtMost),
            (">=", By::AtLeast),
            ("=", By::Equal),
            ("<", By::Less),
            (">", By::More),
        ];
        let said = signs.iter().find(|(sign, _)| whole.starts_with(sign));
        let (text, by) = said.map_or((whole.as_str(), By::Equal), |(sign, by)| (&whole[sign.len()..], *by));
        let n = if text.trim().is_empty() { None } else { Words::reads_as_number(text) };
        if let Some(n) = n {
            return Ok(if by == By::Equal { Judge::Near(n) } else { Judge::Number(by, n) });
        }
        if text.is_empty() {
            return Ok(match by {
                By::Equal if said.is_none() => Judge::Blank,
                By::Equal => Judge::Empty,
                By::Unequal => Judge::Filled,
                _ => Judge::Never,
            });
        }
        for (word, truth) in [("true", true), ("false", false)] {
            if text.eq_ignore_ascii_case(word) {
                return Ok(Judge::Truth(by, truth));
            }
        }
        let turned = by == By::Unequal;
        if let Some(code) = FAILURES.iter().position(|known| known.eq_ignore_ascii_case(text)) {
            return Ok(Judge::Failure { failure: Failure::from_code(code as u8), turned });
        }
        if matches!(by, By::Equal | By::Unequal) {
            if has_wildcard(text) {
                return Err(Stop::Instead);
            }
            return Ok(Judge::Words { text: self.words.of(text), turned });
        }
        Ok(Judge::TextOrder(by, self.words.of(text)))
    }
    pub fn fits(&mut self, judge: Judge, value: Scalar) -> bool {
        match judge {
            Judge::Near(n) => match value {
                Scalar::Number(v) => leftover(v, n, v - n) == 0.0,
                Scalar::Text(id) => self.words.number(id) == Some(n),
                _ => false,
            },
            Judge::Number(by, n) => match value {
                Scalar::Number(v) => by_order(by, leftover(v, n, v - n)),
                _ => by == By::Unequal,
            },
            Judge::Words { text, turned } => matches!(value, Scalar::Text(id) if self.words.same(id, text)) != turned,
            Judge::TextOrder(by, text) => {
                matches!(value, Scalar::Text(id) if by_order(by, f64::from(self.words.compare(id, text))))
            }
            Judge::Blank => match value {
                Scalar::Null => true,
                Scalar::Text(id) => self.words.at(id).is_empty(),
                _ => false,
            },
            Judge::Empty => value == Scalar::Null,
            Judge::Filled => value != Scalar::Null,
            Judge::Truth(by, truth) => match value {
                Scalar::Truth(v) => by_order(by, f64::from(v as i32 - truth as i32)),
                _ => by == By::Unequal,
            },
            Judge::Failure { failure, turned } => (value == Scalar::Failure(failure)) != turned,
            Judge::Never => false,
        }
    }
}
