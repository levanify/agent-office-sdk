#[derive(Clone, Copy, PartialEq)]
pub enum Mark {
    Zero,
    Hash,
    Blank,
}
#[derive(Clone, PartialEq)]
pub enum Piece {
    Text(String),
    Skip,
    Fill,
    Digit(Mark),
    Point,
    Power(char, bool),
    Date(char, usize),
    Elapsed(char, usize),
    SplitSecond(usize),
    HalfDay(String, String),
    Value,
    General,
    Comma,
    Percent,
    Slash,
    LiteralDigit(char),
}
#[derive(Clone, Copy, PartialEq)]
pub enum Kind {
    Number,
    Scientific,
    Date,
    General,
    Text,
}
#[derive(Clone, Copy)]
pub struct Condition {
    pub compare: &'static str,
    pub than: f64,
}
pub struct Section {
    pub kind: Kind,
    pub pieces: Vec<Piece>,
    pub condition: Option<Condition>,
    pub grouped: bool,
    pub shift: i64,
}
pub struct Format {
    pub sections: Vec<Section>,
    pub conditional: bool,
}

const ENGLISH: [i64; 6] = [0x409, 0x809, 0xc09, 0x1009, 0x1409, 0x4809];
const COMPARES: [&str; 6] = ["<=", ">=", "<>", "<", ">", "="];
pub const MINUTE: char = 'n';

pub fn read(code: &str) -> Option<Format> {
    if code.chars().any(|c| c as u32 > 0xffff) {
        return None;
    }
    let letters: Vec<char> = code.chars().collect();
    let sections = split(&letters).into_iter().map(read_section).collect::<Option<Vec<_>>>()?;
    let conditional = sections.iter().any(|s| s.condition.is_some());
    Some(Format { sections, conditional })
}
fn split(code: &[char]) -> Vec<&[char]> {
    let mut found = Vec::new();
    let (mut from, mut at, mut quoted, mut bracket) = (0, 0, false, false);
    while at < code.len() {
        match code[at] {
            '"' => quoted = !quoted,
            _ if quoted => {}
            '\\' | '_' | '*' => at += 1,
            '[' => bracket = true,
            ']' => bracket = false,
            ';' if !bracket => {
                found.push(&code[from..at]);
                from = at + 1;
            }
            _ => {}
        }
        at += 1;
    }
    found.push(&code[from..]);
    found
}
fn read_section(text: &[char]) -> Option<Section> {
    let (loose, condition) = read_pieces(text)?;
    let kind = kind_of(&loose)?;
    if kind == Kind::Date {
        return Some(Section { kind, pieces: date_pieces(&loose), condition, grouped: false, shift: 0 });
    }
    let (pieces, grouped, shift) = number_pieces(loose);
    Some(Section { kind, pieces, condition, grouped, shift })
}
fn is_digit(piece: &Piece) -> bool {
    matches!(piece, Piece::Digit(_))
}
fn kind_of(loose: &[Piece]) -> Option<Kind> {
    if loose.iter().any(|p| matches!(p, Piece::Date(..) | Piece::Elapsed(..) | Piece::HalfDay(..))) {
        return Some(Kind::Date);
    }
    if loose.contains(&Piece::General) {
        return Some(Kind::General);
    }
    if loose.contains(&Piece::Value) {
        return Some(Kind::Text);
    }
    if loose.iter().any(|p| matches!(p, Piece::Power(..))) {
        return Some(Kind::Scientific);
    }
    let is_fraction = loose.iter().position(|p| *p == Piece::Slash).is_some_and(|slash| {
        let below = |p: &Piece| is_digit(p) || matches!(p, Piece::LiteralDigit(_));
        loose[..slash].iter().any(is_digit) && loose[slash..].iter().any(below)
    });
    if is_fraction { None } else { Some(Kind::Number) }
}
fn starts(rest: &[char], with: &str) -> bool {
    let mut at = 0;
    for c in with.chars() {
        if !rest.get(at).is_some_and(|r| r.eq_ignore_ascii_case(&c)) {
            return false;
        }
        at += 1;
    }
    true
}
fn read_pieces(text: &[char]) -> Option<(Vec<Piece>, Option<Condition>)> {
    let mut found = Vec::new();
    let mut condition = None;
    let mut at = 0;
    let end_at = |c: char, from: usize| {
        let place = text.get(from..).and_then(|rest| rest.iter().position(|&x| x == c));
        place.map_or(text.len(), |place| from + place)
    };
    while at < text.len() {
        let c = text[at];
        let rest = &text[at..];
        let next = text.get(at + 1).copied();
        match c {
            '"' => {
                let to = end_at('"', at + 1);
                found.push(Piece::Text(text[at + 1..to].iter().collect()));
                at = to + 1;
                continue;
            }
            '\\' => {
                found.push(Piece::Text(next.into_iter().collect()));
                at += 2;
                continue;
            }
            '_' => {
                found.push(Piece::Skip);
                at += 2;
                continue;
            }
            '*' => {
                found.push(Piece::Fill);
                at += 2;
                continue;
            }
            '[' => {
                let to = end_at(']', at);
                let inside: String = text[at + 1..to].iter().collect();
                match bracketed(&inside)? {
                    Inside::Piece(piece) => found.push(piece),
                    Inside::Condition(one) => condition = Some(one),
                    Inside::Nothing => {}
                }
                at = to + 1;
                continue;
            }
            _ => {}
        }
        if starts(rest, "general") {
            found.push(Piece::General);
            at += 7;
            continue;
        }
        if starts(rest, "am/pm") {
            found.push(Piece::HalfDay("AM".to_owned(), "PM".to_owned()));
            at += 5;
            continue;
        }
        if starts(rest, "a/p") {
            found.push(Piece::HalfDay(c.to_string(), rest[2].to_string()));
            at += 3;
            continue;
        }
        let lower = c.to_ascii_lowercase();
        let after = text.get(at + 2);
        if lower == 'e' && matches!(next, Some('+' | '-')) && after.is_some_and(|x| !('1'..='9').contains(x)) {
            found.push(Piece::Power(c, next == Some('+')));
            at += 2;
            continue;
        }
        if matches!(lower, 'y' | 'm' | 'd' | 'h' | 's' | 'b' | 'e') {
            let count = rest.iter().take_while(|x| x.to_ascii_lowercase() == lower).count();
            found.push(if lower == 'e' { Piece::Date('y', 4) } else { Piece::Date(lower, count) });
            at += count;
            continue;
        }
        at += 1;
        found.push(match c {
            '0' => Piece::Digit(Mark::Zero),
            '#' => Piece::Digit(Mark::Hash),
            '?' => Piece::Digit(Mark::Blank),
            '.' => Piece::Point,
            ',' => Piece::Comma,
            '%' => Piece::Percent,
            '/' => Piece::Slash,
            '@' => Piece::Value,
            '1'..='9' => Piece::LiteralDigit(c),
            _ => Piece::Text(c.to_string()),
        });
    }
    Some((found, condition))
}
enum Inside {
    Piece(Piece),
    Condition(Condition),
    Nothing,
}
fn bracketed(inside: &str) -> Option<Inside> {
    if let Some(money) = inside.strip_prefix('$') {
        let (symbol, tail) = money.split_once('-').unwrap_or((money, ""));
        if !symbol.is_empty() {
            return Some(Inside::Piece(Piece::Text(symbol.to_owned())));
        }
        let is_known = tail.is_empty() || i64::from_str_radix(tail, 16).is_ok_and(|code| ENGLISH.contains(&code));
        return if is_known { Some(Inside::Nothing) } else { None };
    }
    let lower = inside.to_ascii_lowercase();
    if let Some(first @ ('h' | 'm' | 's')) = lower.chars().next()
        && lower.chars().all(|c| c == first)
    {
        return Some(Inside::Piece(Piece::Elapsed(first, lower.len())));
    }
    let said = inside.trim();
    let Some(compare) = COMPARES.into_iter().find(|sign| said.starts_with(sign)) else {
        return Some(Inside::Nothing);
    };
    let number = said[compare.len()..].trim_start();
    let is_plain = number.bytes().all(|b| b.is_ascii_digit() || b == b'.' || b == b'-');
    let than = number.parse().ok().filter(|_| is_plain)?;
    Some(Inside::Condition(Condition { compare, than }))
}
fn as_written(piece: Piece) -> Piece {
    match piece {
        Piece::Comma => Piece::Text(",".to_owned()),
        Piece::Percent => Piece::Text("%".to_owned()),
        Piece::Slash => Piece::Text("/".to_owned()),
        Piece::LiteralDigit(c) => Piece::Text(c.to_string()),
        other => other,
    }
}
fn date_pieces(loose: &[Piece]) -> Vec<Piece> {
    let letter = |p: &Piece| match p {
        Piece::Date(letter, _) | Piece::Elapsed(letter, _) => Some(*letter),
        _ => None,
    };
    let counted = |wanted: char| loose.iter().any(|p| matches!(p, Piece::Elapsed(c, _) if *c == wanted));
    let mut found = Vec::new();
    let mut at = 0;
    while at < loose.len() {
        let before = loose[..at].iter().rev().find_map(letter);
        let after = loose[at + 1..].iter().find_map(letter);
        let zeros = loose[at + 1..].iter().take_while(|p| **p == Piece::Digit(Mark::Zero)).count();
        found.push(match &loose[at] {
            Piece::Date(c @ ('h' | 's'), count) if counted(*c) => Piece::Elapsed(*c, *count),
            Piece::Date('m', count)
                if *count <= 2
                    && (before == Some('h')
                        || after == Some('s')
                        || (before == Some('s') && after != Some('d') && after != Some('y'))) =>
            {
                Piece::Date(MINUTE, *count)
            }
            Piece::Point if zeros > 0 => {
                at += zeros;
                Piece::SplitSecond(zeros)
            }
            other => as_written(other.clone()),
        });
        at += 1;
    }
    found
}
fn number_pieces(loose: Vec<Piece>) -> (Vec<Piece>, bool, i64) {
    let end = loose.iter().position(|p| matches!(p, Piece::Point | Piece::Power(..))).unwrap_or(loose.len());
    let first = loose.iter().position(is_digit).unwrap_or(loose.len());
    let last = loose[..end].iter().rposition(is_digit);
    let (mut grouped, mut shift) = (false, 0);
    let mut pieces = Vec::new();
    for (at, piece) in loose.into_iter().enumerate() {
        match piece {
            Piece::Comma if at > first && last.is_some_and(|last| at < last) => grouped = true,
            Piece::Comma if at > first => shift -= 3,
            other => {
                if other == Piece::Percent {
                    shift += 2;
                }
                pieces.push(as_written(other));
            }
        }
    }
    (pieces, grouped, shift)
}
