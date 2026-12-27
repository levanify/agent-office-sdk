use crate::maths::leftover;
use crate::program::By;
use crate::scalar::{Block, Scalar};

fn factor(value: Scalar) -> f64 {
    match value {
        Scalar::Number(n) => n,
        Scalar::Truth(b) => f64::from(b),
        _ => f64::NAN,
    }
}
fn each(a: &Block, b: &Block, work: impl Fn(Scalar, Scalar) -> Option<Scalar>) -> Option<Vec<Scalar>> {
    let mut found = Vec::with_capacity(a.values.len().max(b.values.len()));
    if a.rows == b.rows && a.columns == b.columns {
        for (&x, &y) in a.values.iter().zip(&b.values) {
            found.push(work(x, y)?);
        }
    } else if let [y] = *b.values.as_slice() {
        for &x in &a.values {
            found.push(work(x, y)?);
        }
    } else if let [x] = *a.values.as_slice() {
        for &y in &b.values {
            found.push(work(x, y)?);
        }
    } else {
        return None;
    }
    Some(found)
}
fn finite(n: f64) -> Option<Scalar> {
    if n.is_finite() { Some(Scalar::Number(n)) } else { None }
}
fn worked(a: &Block, b: &Block, work: impl Fn(f64, f64) -> f64) -> Option<Vec<Scalar>> {
    each(a, b, |x, y| finite(work(factor(x), factor(y))))
}
fn ordered(a: &Block, b: &Block, fits: impl Fn(f64) -> bool) -> Option<Vec<Scalar>> {
    each(a, b, |x, y| match (x, y) {
        (Scalar::Number(x), Scalar::Number(y)) => Some(Scalar::Truth(fits(leftover(x, y, x - y)))),
        _ => None,
    })
}
pub fn together(by: By, last: bool, a: &Block, b: &Block) -> Option<Vec<Scalar>> {
    match by {
        By::Multiply => worked(a, b, |x, y| x * y),
        By::Add if last => worked(a, b, |x, y| leftover(x, y, x + y)),
        By::Add => worked(a, b, |x, y| x + y),
        By::Subtract if last => worked(a, b, |x, y| leftover(x, y, x - y)),
        By::Subtract => worked(a, b, |x, y| x - y),
        By::Equal => ordered(a, b, |gap| gap == 0.0),
        By::Unequal => ordered(a, b, |gap| gap != 0.0),
        By::Less => ordered(a, b, |gap| gap < 0.0),
        By::More => ordered(a, b, |gap| gap > 0.0),
        By::AtMost => ordered(a, b, |gap| gap <= 0.0),
        By::AtLeast => ordered(a, b, |gap| gap >= 0.0),
        _ => None,
    }
}
