#[derive(Clone)]
pub struct Decimal {
    pub digits: String,
    pub point: i64,
}

const NOTHING: Decimal = Decimal { digits: String::new(), point: 0 };
const PLACES: usize = 14;

fn without_end_zeros(digits: &str, point: i64) -> Decimal {
    let kept = digits.trim_end_matches('0');
    if kept.is_empty() { NOTHING } else { Decimal { digits: kept.to_owned(), point } }
}
impl Decimal {
    pub fn of(value: f64) -> Self {
        let size = value.abs();
        let near = format!("{:.*e}", PLACES + 1, size);
        let (mantissa, power) = near.split_once('e').unwrap_or(("0", "0"));
        let power: i64 = power.parse().unwrap_or(0);
        if !mantissa.ends_with('5') {
            let text = format!("{size:.PLACES$e}");
            let (mantissa, power) = text.split_once('e').unwrap_or(("0", "0"));
            return without_end_zeros(&mantissa.replace('.', ""), power.parse().unwrap_or(0) + 1);
        }
        let exact = format!("{size:.60e}");
        let digits = exact.split('e').next().unwrap_or("0").replace('.', "");
        let whole = Decimal { digits, point: power + 1 };
        whole.rounded(PLACES as i64 - power)
    }
    pub fn is_nothing(&self) -> bool {
        self.digits.is_empty()
    }
    pub fn shifted(&self, by: i64) -> Self {
        if self.is_nothing() { NOTHING } else { Decimal { digits: self.digits.clone(), point: self.point + by } }
    }
    pub fn rounded(&self, places: i64) -> Self {
        let kept = self.point + places;
        if kept >= self.digits.len() as i64 {
            return self.clone();
        }
        if kept < 0 {
            return NOTHING;
        }
        let head = &self.digits[..kept as usize];
        if self.digits.as_bytes()[kept as usize] < b'5' {
            return without_end_zeros(head, self.point);
        }
        let before = head.trim_end_matches('9');
        let Some(last) = before.bytes().last() else {
            return Decimal { digits: "1".to_owned(), point: self.point + 1 };
        };
        let mut digits = before[..before.len() - 1].to_owned();
        digits.push((last + 1) as char);
        Decimal { digits, point: self.point }
    }
    pub fn whole(&self) -> String {
        let room = self.point.max(0) as usize;
        let mut found = self.digits[..room.min(self.digits.len())].to_owned();
        while found.len() < room {
            found.push('0');
        }
        found
    }
    pub fn after_point(&self) -> String {
        match usize::try_from(self.point) {
            Ok(from) => self.digits.get(from..).unwrap_or("").to_owned(),
            Err(_) => "0".repeat(-self.point as usize) + &self.digits,
        }
    }
}

const WIDTH: i64 = 11;
fn plain(x: &Decimal) -> String {
    let (whole, after) = (x.whole(), x.after_point());
    let whole = if x.point > 0 { &whole } else { "0" };
    if after.is_empty() { whole.to_owned() } else { format!("{whole}.{after}") }
}
fn with_power(x: &Decimal, places: i64) -> String {
    let one = x.shifted(1 - x.point).rounded(places);
    let power = x.point - 1 + i64::from(one.point > 1);
    let first = one.digits.get(..1).unwrap_or("0");
    let rest = one.digits.get(1..).unwrap_or("");
    let point = if rest.is_empty() { "" } else { "." };
    let sign = if power < 0 { '-' } else { '+' };
    format!("{first}{point}{rest}E{sign}{:02}", power.abs())
}
pub fn general(size: f64) -> String {
    let x = Decimal::of(size);
    if x.is_nothing() {
        return "0".to_owned();
    }
    let whole = plain(&x);
    if whole.len() as i64 <= WIDTH {
        return whole;
    }
    let front = x.point.max(1);
    if x.point > -4 && front <= WIDTH {
        let short = x.rounded((WIDTH - front - 1).max(0));
        let text = plain(&short);
        if !short.is_nothing() && text.len() as i64 <= WIDTH {
            return text;
        }
    }
    let tail = if (x.point - 1).abs() >= 100 { 5 } else { 4 };
    with_power(&x, 5.min(WIDTH - tail - 2))
}
