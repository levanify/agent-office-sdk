use crate::scalar::Failure;

pub const LAST: f64 = 2_958_465.0;

pub struct Day {
    pub serial: f64,
    pub year: i64,
    pub month: i64,
    pub day: i64,
}

pub fn day_of(serial: f64) -> Result<Day, Failure> {
    let whole = serial.floor();
    if !(0.0..=LAST).contains(&whole) {
        return Err(Failure::Number);
    }
    let n = whole as i64;
    if n == 0 {
        return Ok(Day { serial: whole, year: 1900, month: 1, day: 0 });
    }
    if n == 60 {
        return Ok(Day { serial: whole, year: 1900, month: 2, day: 29 });
    }
    let z = if n < 60 { n + 1 } else { n } + 693_899;
    let era = z / 146_097;
    let in_era = z - era * 146_097;
    let year_of_era = (in_era - in_era / 1460 + in_era / 36_524 - in_era / 146_096) / 365;
    let day_of_year = in_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
    let part = (5 * day_of_year + 2) / 153;
    let month = if part < 10 { part + 3 } else { part - 9 };
    Ok(Day {
        serial: whole,
        year: year_of_era + era * 400 + i64::from(month <= 2),
        month,
        day: day_of_year - (153 * part + 2) / 5 + 1,
    })
}
fn days_before(year: i64, month: i64) -> i64 {
    let count = year * 12 + month - 1;
    let (year, month) = (count.div_euclid(12), count.rem_euclid(12) + 1);
    let shifted = if month <= 2 { year - 1 } else { year };
    let era = shifted.div_euclid(400);
    let year_of_era = shifted - era * 400;
    let day_of_year = (153 * (if month > 2 { month - 3 } else { month + 9 }) + 2) / 5;
    era * 146_097 + year_of_era * 365 + year_of_era / 4 - year_of_era / 100 + day_of_year - 693_899
}
pub fn serial_for(year: i64, month: i64, day: f64) -> Option<f64> {
    let first = days_before(year, month);
    let first = if first <= 60 { first - 1 } else { first };
    let serial = first as f64 + day.trunc() - 1.0;
    if (0.0..=LAST).contains(&serial) { Some(serial) } else { None }
}
pub fn month_length(year: i64, month: i64) -> i64 {
    match month {
        2 if year == 1900 => 29,
        2 if year % 4 == 0 && (year % 100 != 0 || year % 400 == 0) => 29,
        2 => 28,
        4 | 6 | 9 | 11 => 30,
        _ => 31,
    }
}
pub fn months_later(from: &Day, months: f64, day: Option<i64>) -> Result<f64, Failure> {
    if months.abs() > 200_000.0 {
        return Err(Failure::Number);
    }
    let count = from.year * 12 + from.month - 1 + months as i64;
    let (year, month) = (count.div_euclid(12), count.rem_euclid(12) + 1);
    let length = if year == 1900 && month == 2 { 28 } else { month_length(year, month) };
    serial_for(year, month, day.map_or(length, |day| day.min(length)) as f64).ok_or(Failure::Number)
}
