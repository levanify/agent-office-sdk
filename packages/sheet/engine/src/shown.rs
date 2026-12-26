use crate::dates::day_of;
use crate::decimals::{Decimal, general};
use crate::formats::{Condition, Format, Kind, MINUTE, Mark, Piece, Section};

pub enum Shown {
    Text(String),
    Impossible,
    Elsewhere,
}
const LAST_DAY: f64 = 2_958_465.0;
const DAYS_TO_1904: f64 = 1_462.0;
const SECONDS_IN_DAY: f64 = 86_400.0;
const MONTHS: [&str; 12] = [
    "January",
    "February",
    "March",
    "April",
    "May",
    "June",
    "July",
    "August",
    "September",
    "October",
    "November",
    "December",
];
const DAYS: [&str; 7] = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

pub fn text_as(value: &str, format: &Format) -> String {
    let last = format.sections.last().filter(|s| s.kind == Kind::Text);
    let Some(section) = format.sections.get(3).or(last).filter(|s| s.kind != Kind::General) else {
        return value.to_owned();
    };
    let mut out = String::new();
    for piece in &section.pieces {
        if *piece == Piece::Value { out.push_str(value) } else { put(&mut out, piece) }
    }
    out
}
pub fn number_as(value: f64, format: &Format, date1904: bool) -> Shown {
    let plain =
        Section { kind: Kind::General, pieces: vec![Piece::General], condition: None, grouped: false, shift: 0 };
    let Some((section, signed)) = choose(value, format, &plain) else {
        return Shown::Impossible;
    };
    let mut out = String::new();
    let is_negative = signed && value < 0.0 && !section.pieces.is_empty() && !Decimal::of(value).is_nothing();
    match section.kind {
        Kind::Date => return date_as(value, section, date1904),
        Kind::Number => number_text(&mut out, value, section, is_negative),
        _ => {
            if is_negative {
                out.push('-');
            }
            if section.kind == Kind::Scientific {
                scientific_text(&mut out, value, section);
            } else {
                for piece in &section.pieces {
                    if matches!(piece, Piece::General | Piece::Value) {
                        out.push_str(&general(value.abs()));
                    } else {
                        put(&mut out, piece);
                    }
                }
            }
        }
    }
    Shown::Text(out)
}
fn put(out: &mut String, piece: &Piece) {
    match piece {
        Piece::Text(text) => out.push_str(text),
        Piece::Skip => out.push(' '),
        _ => {}
    }
}
fn fits(value: f64, condition: &Condition) -> bool {
    let than = condition.than;
    match condition.compare {
        "<" => value < than,
        "<=" => value <= than,
        ">" => value > than,
        ">=" => value >= than,
        "=" => value == than,
        _ => value != than,
    }
}
fn only_negative(condition: Option<&Condition>) -> bool {
    condition
        .is_some_and(|c| (c.than < 0.0 && matches!(c.compare, "<" | "<=" | "=")) || (c.than == 0.0 && c.compare == "<"))
}
fn choose<'a>(value: f64, format: &'a Format, plain: &'a Section) -> Option<(&'a Section, bool)> {
    let all = &format.sections;
    let ends_in_text = all.len() < 4 && all.len() > 1 && all.last().is_some_and(|s| s.kind == Kind::Text);
    let numbers = if ends_in_text { &all[..all.len() - 1] } else { &all[..all.len().min(3)] };
    let first = &numbers[0];
    let third = numbers.get(2);
    let Some(second) = numbers.get(1) else {
        let is_fit = first.condition.as_ref().is_none_or(|c| fits(value, c));
        return Some((if is_fit { first } else { plain }, true));
    };
    if !format.conditional {
        let is_first = value > 0.0 || (value == 0.0 && third.is_none());
        return Some((
            if is_first {
                first
            } else if value < 0.0 {
                second
            } else {
                third.unwrap_or(first)
            },
            false,
        ));
    }
    if first.condition.as_ref().map_or(value > 0.0, |c| fits(value, c)) {
        return Some((first, !only_negative(first.condition.as_ref())));
    }
    if second.condition.as_ref().map_or(third.is_none() || value < 0.0, |c| fits(value, c)) {
        return Some((second, !only_negative(second.condition.as_ref())));
    }
    third.map(|third| (third, true))
}
fn marks(pieces: &[Piece]) -> usize {
    pieces.iter().filter(|p| matches!(p, Piece::Digit(_))).count()
}
fn at_point(pieces: &[Piece]) -> Option<usize> {
    pieces.iter().position(|p| *p == Piece::Point)
}
fn number_text(out: &mut String, value: f64, section: &Section, is_negative: bool) {
    let places = at_point(&section.pieces).map_or(0, |point| marks(&section.pieces[point..]));
    let number = Decimal::of(value).shifted(section.shift).rounded(places as i64);
    if is_negative && !number.is_nothing() {
        out.push('-');
    }
    put_number(out, &number, &section.pieces, section.grouped);
}
fn put_number(out: &mut String, x: &Decimal, pieces: &[Piece], grouped: bool) {
    let point = at_point(pieces);
    let front = &pieces[..point.unwrap_or(pieces.len())];
    put_whole(out, &x.whole(), front, grouped, point.is_some() && marks(front) == 0);
    let Some(point) = point else {
        return;
    };
    out.push('.');
    let digits = x.after_point();
    let mut digits = digits.chars();
    for piece in &pieces[point + 1..] {
        let Piece::Digit(mark) = piece else {
            put(out, piece);
            continue;
        };
        match (digits.next(), mark) {
            (Some(digit), _) => out.push(digit),
            (None, Mark::Zero) => out.push('0'),
            (None, Mark::Blank) => out.push(' '),
            (None, Mark::Hash) => {}
        }
    }
}
fn put_whole(out: &mut String, digits: &str, pieces: &[Piece], grouped: bool, always: bool) {
    let mut left = marks(pieces);
    let mut is_first = true;
    let separates = |left: usize| grouped && left > 0 && left.is_multiple_of(3);
    if always {
        out.push_str(digits);
    }
    for piece in pieces {
        let Piece::Digit(mark) = piece else {
            put(out, piece);
            continue;
        };
        let at = digits.len() as i64 - left as i64;
        if is_first && at > 0 {
            for (i, digit) in digits[..at as usize].chars().enumerate() {
                out.push(digit);
                if separates(digits.len() - i - 1) {
                    out.push(',');
                }
            }
        }
        is_first = false;
        let digit = match usize::try_from(at) {
            Ok(at) => digits.as_bytes().get(at).map(|b| *b as char),
            Err(_) if *mark == Mark::Zero => Some('0'),
            Err(_) => None,
        };
        left -= 1;
        if let Some(digit) = digit {
            out.push(digit);
            if separates(left) {
                out.push(',');
            }
        } else if *mark == Mark::Blank {
            out.push(' ');
            if separates(left) {
                out.push(' ');
            }
        }
    }
}
fn scientific_text(out: &mut String, value: f64, section: &Section) {
    let Some(at) = section.pieces.iter().position(|p| matches!(p, Piece::Power(..))) else {
        return;
    };
    let (front, back) = (&section.pieces[..at], &section.pieces[at + 1..]);
    let point = at_point(front);
    let step = marks(&front[..point.unwrap_or(front.len())]).max(1) as i64;
    let places = point.map_or(0, |point| marks(&front[point..])) as i64;
    let x = Decimal::of(value);
    let mut power = if x.is_nothing() { 0 } else { (x.point - 1).div_euclid(step) * step };
    let mut shown = x.shifted(-power).rounded(places);
    if shown.point > step {
        power += step;
        shown = x.shifted(-power).rounded(places);
    }
    let mut front = front.to_vec();
    if x.is_nothing() {
        for piece in front.iter_mut().take(point.unwrap_or(usize::MAX)) {
            if let Piece::Digit(mark) = piece {
                *mark = Mark::Zero;
            }
        }
    }
    put_number(out, &shown, &front, section.grouped);
    let Piece::Power(letter, plus) = section.pieces[at] else {
        return;
    };
    out.push(letter);
    let first = back.iter().position(|p| matches!(p, Piece::Digit(_))).unwrap_or(0);
    for piece in &back[..first] {
        put(out, piece);
    }
    if power < 0 {
        out.push('-');
    } else if plus {
        out.push('+');
    }
    let mut back = back[first..].to_vec();
    if let Some(Piece::Digit(mark)) = back.iter_mut().rfind(|p| matches!(p, Piece::Digit(_))) {
        *mark = Mark::Zero;
    }
    let digits = if power == 0 { String::new() } else { power.abs().to_string() };
    put_whole(out, &digits, &back, false, false);
}
fn date_as(value: f64, section: &Section, date1904: bool) -> Shown {
    let shift = if date1904 { DAYS_TO_1904 } else { 0.0 };
    if value.abs() >= LAST_DAY + 1.0 - shift || (value < 0.0 && !date1904) {
        return Shown::Impossible;
    }
    if value < 0.0 {
        return Shown::Elsewhere;
    }
    let split = section.pieces.iter().map(|p| if let Piece::SplitSecond(count) = p { (*count).min(3) } else { 0 });
    let places = split.max().unwrap_or(0);
    let unit = [1.0, 10.0, 100.0, 1000.0][places];
    let near: f64 = format!("{:.5}", value * SECONDS_IN_DAY).parse().unwrap_or(0.0);
    let parts = (near * unit + 0.5).floor();
    let seconds = (parts / unit).floor();
    let days = (seconds / SECONDS_IN_DAY).floor();
    let in_day = (seconds - days * SECONDS_IN_DAY) as i64;
    let split = format!("{:0places$}", (parts - seconds * unit) as i64);
    let Ok(day) = day_of(days + shift) else {
        return Shown::Elsewhere;
    };
    let weekday = DAYS[(day.serial as i64 - 1).rem_euclid(7) as usize];
    let month = MONTHS[(day.month - 1) as usize];
    let is_twelve = section.pieces.iter().any(|p| matches!(p, Piece::HalfDay(..)));
    let seconds = seconds as i64;
    let hour = in_day / 3600;
    let mut out = String::new();
    for piece in &section.pieces {
        let (number, room) = match piece {
            Piece::Elapsed('h', count) => (seconds / 3600, *count),
            Piece::Elapsed('m', count) => (seconds / 60, *count),
            Piece::Elapsed(_, count) => (seconds, *count),
            Piece::HalfDay(am, pm) => {
                out.push_str(if hour < 12 { am } else { pm });
                continue;
            }
            Piece::SplitSecond(count) => {
                out.push('.');
                out.push_str(&format!("{split:0<count$}"));
                continue;
            }
            Piece::Point => {
                out.push('.');
                continue;
            }
            Piece::Digit(mark) => {
                if *mark == Mark::Zero {
                    out.push('0');
                }
                continue;
            }
            Piece::Date('h', count) => (if is_twelve { (hour + 11) % 12 + 1 } else { hour }, (*count).min(2)),
            Piece::Date(MINUTE, count) => (in_day / 60 % 60, (*count).min(2)),
            Piece::Date('s', count) => (in_day % 60, (*count).min(2)),
            Piece::Date(letter @ ('y' | 'b'), count) => {
                let year = if *letter == 'b' { day.year + 543 } else { day.year };
                if *count <= 2 { (year % 100, 2) } else { (year, 4) }
            }
            Piece::Date(letter, count) if *count >= 3 => {
                let name = if *letter == 'd' { weekday } else { month };
                let is_letter = *letter == 'm' && *count == 5;
                let length = if is_letter {
                    1
                } else if *count == 3 {
                    3
                } else {
                    name.len()
                };
                out.push_str(&name[..length]);
                continue;
            }
            Piece::Date('d', count) => (day.day, *count),
            Piece::Date(_, count) => (day.month, *count),
            other => {
                put(&mut out, other);
                continue;
            }
        };
        out.push_str(&format!("{number:0room$}"));
    }
    Shown::Text(out)
}
