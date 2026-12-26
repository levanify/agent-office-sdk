use crate::engine::Engine;
use crate::functions::Function;
use crate::scalar::{Failure, Found, Scalar, Stop};

const LONGEST: usize = 32_767;

fn wrong<T>() -> Found<T> {
    Err(Stop::Fail(Failure::Value))
}
fn units(text: &str) -> usize {
    if text.is_ascii() { text.len() } else { text.encode_utf16().count() }
}
fn cut(text: &str, by: &str, which: i64) -> Option<(usize, usize)> {
    if by.is_empty() {
        return Some((if which > 0 { 0 } else { text.len() }, 0));
    }
    let mut cuts = text.match_indices(by).map(|(at, found)| (at, found.len()));
    if which > 0 {
        return cuts.nth(which as usize - 1);
    }
    let all: Vec<_> = cuts.collect();
    all.len().checked_sub(which.unsigned_abs() as usize).map(|at| all[at])
}
fn between(text: &str, from: f64, length: f64) -> &str {
    let from = (from as usize).min(text.len());
    &text[from..from.saturating_add(length as usize).min(text.len())]
}

impl Engine {
    pub fn worded(&mut self, function: Function, given: &[Scalar]) -> Found<Scalar> {
        let text = self.text(given[0])?;
        let made = match function {
            Function::Trim => text.split(' ').filter(|word| !word.is_empty()).collect::<Vec<_>>().join(" "),
            Function::Len => return Ok(Scalar::Number(units(&text) as f64)),
            Function::TextBefore | Function::TextAfter => {
                let which = given.get(2).map_or(Ok(1.0), |&which| self.number(which))?.trunc();
                let by = self.text(given[1])?;
                if text.is_empty() {
                    return Ok(Scalar::Text(self.words.of("")));
                }
                if which == 0.0 || which.abs() > units(&text) as f64 {
                    return wrong();
                }
                let Some((at, length)) = cut(&text, &by, which as i64) else {
                    return Err(Stop::Fail(Failure::Missing));
                };
                if function == Function::TextBefore { text[..at].to_owned() } else { text[at + length..].to_owned() }
            }
            Function::Substitute => {
                let (old, next) = (self.text(given[1])?, self.text(given[2])?);
                let which = given.get(3).map(|&which| self.number(which)).transpose()?;
                if which.is_some_and(|which| which < 1.0) {
                    return wrong();
                }
                if old.is_empty() {
                    text
                } else if let Some(which) = which {
                    let at = text.match_indices(old.as_str()).nth(which.trunc() as usize - 1).map(|(at, _)| at);
                    match at {
                        Some(at) => format!("{}{}{}", &text[..at], next, &text[at + old.len()..]),
                        None => text,
                    }
                } else {
                    text.replace(old.as_str(), &next)
                }
            }
            _ => {
                let first = given.get(1).map_or(Ok(1.0), |&n| self.number(n))?;
                let second = given.get(2).map_or(Ok(0.0), |&n| self.number(n))?;
                if !text.is_ascii() {
                    return Err(Stop::Later);
                }
                let first = first.trunc() - if function == Function::Mid { 1.0 } else { 0.0 };
                if first < 0.0 || second < 0.0 || given.len() == 2 && first == 0.0 && given[1] != Scalar::Number(0.0) {
                    return if first < 0.0 || second < 0.0 { wrong() } else { Err(Stop::Later) };
                }
                match function {
                    Function::Left => between(&text, 0.0, first),
                    Function::Right => between(&text, (text.len() as f64 - first).max(0.0), first),
                    _ => between(&text, first, second.trunc()),
                }
                .to_owned()
            }
        };
        if made.len() > LONGEST { Err(Stop::Later) } else { Ok(Scalar::Text(self.words.of(&made))) }
    }
}
