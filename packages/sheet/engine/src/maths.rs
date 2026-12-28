/*! Follows e_exp.c, e_log.c and e_pow.c of fdlibm. Copyright (C) 1993 by Sun Microsystems, Inc. All rights reserved. Permission to use, copy, modify, and distribute this software is freely granted, provided that this notice is preserved. SPDX-License-Identifier: SunPro */
use crate::scalar::Failure;

const TWO_TO_53: f64 = 9007199254740992.0;
const BIG: f64 = 1e300;
const SMALL: f64 = 1e-300;
const SPLITTER: f64 = 134217729.0;
const MOST_WHOLE: f64 = 1024.0;

fn high(x: f64) -> i32 {
    (x.to_bits() >> 32) as i32
}
fn low(x: f64) -> i32 {
    x.to_bits() as i32
}
fn with_high(x: f64, high: i32) -> f64 {
    f64::from_bits((x.to_bits() & 0xffff_ffff) | ((high as u32 as u64) << 32))
}
fn without_low(x: f64) -> f64 {
    f64::from_bits(x.to_bits() & 0xffff_ffff_0000_0000)
}
fn scaled(x: f64, by: i32) -> f64 {
    let power = |n: i32| with_high(0.0, (n + 1023) << 20);
    if by > 1023 {
        return if by > 2046 {
            x * power(1023) * power(1023) * power((by - 2046).min(1023))
        } else {
            x * power(1023) * power(by - 1023)
        };
    }
    if by < -1022 { x * power(-1022 + 54) * power((by + 1022).max(-1022)) * power(-54) } else { x * power(by) }
}
fn lost(a: f64, b: f64, product: f64) -> f64 {
    let (p, q) = (SPLITTER * a, SPLITTER * b);
    let (a_high, b_high) = (p - (p - a), q - (q - b));
    let (a_low, b_low) = (a - a_high, b - b_high);
    a_low * b_low - (product - a_high * b_high - a_low * b_high - a_high * b_low)
}
fn whole_power(x: f64, n: i32) -> Option<f64> {
    let (mut base_high, mut base_low, mut up, mut down) = (x.abs(), 0.0, 1.0, 0.0);
    let mut left = n.abs();
    loop {
        if left & 1 == 1 {
            let product = up * base_high;
            let error = lost(up, base_high, product) + (up * base_low + down * base_high);
            up = product + error;
            down = error - (up - product);
        }
        left >>= 1;
        if left == 0 {
            break;
        }
        let square = base_high * base_high;
        let error = lost(base_high, base_high, square) + 2.0 * base_high * base_low;
        base_high = square + error;
        base_low = error - (base_high - square);
    }
    let fits = |x: f64| x > 1e-280 && x < 1e280;
    if !fits(up) || !fits(base_high) {
        return None;
    }
    let sign = if x < 0.0 && n & 1 != 0 { -1.0 } else { 1.0 };
    if n > 0 {
        return Some(sign * up);
    }
    let q = 1.0 / up;
    let product = q * up;
    Some(sign * (q + q * (1.0 - product - lost(q, up, product) - q * down)))
}

pub fn power(x: f64, y: f64) -> f64 {
    if y == 0.0 {
        return 1.0;
    }
    if x.is_nan() || y.is_nan() {
        return f64::NAN;
    }
    if y.trunc() == y && y.abs() <= MOST_WHOLE && x.is_finite() && x != 0.0 {
        if let Some(exact) = whole_power(x, y as i32) {
            return exact;
        }
    }
    let (hx, hy, ly, lx) = (high(x), high(y), low(y), low(x));
    let (ix, iy) = (hx & 0x7fffffff, hy & 0x7fffffff);
    let mut whole = 0;
    if hx < 0 {
        if iy >= 0x43400000 {
            whole = 2;
        } else if iy >= 0x3ff00000 {
            let k = (iy >> 20) - 0x3ff;
            if k > 20 {
                let j = ((ly as u32) >> (52 - k)) as i32;
                if j << (52 - k) == ly {
                    whole = 2 - (j & 1);
                }
            } else if ly == 0 {
                let j = iy >> (20 - k);
                if j << (20 - k) == iy {
                    whole = 2 - (j & 1);
                }
            }
        }
    }
    if !y.is_finite() {
        return if ix == 0x3ff00000 && lx == 0 {
            f64::NAN
        } else if ix >= 0x3ff00000 {
            if hy >= 0 { y } else { 0.0 }
        } else if hy < 0 {
            -y
        } else {
            0.0
        };
    }
    if y.abs() == 1.0 {
        return if hy < 0 { 1.0 / x } else { x };
    }
    if hy == 0x40000000 && ly == 0 {
        return x * x;
    }
    if hy == 0x3fe00000 && ly == 0 && hx >= 0 {
        return x.sqrt();
    }
    let ax = x.abs();
    if lx == 0 && (ix == 0x7ff00000 || ix == 0 || ix == 0x3ff00000) {
        let z = if hy < 0 { 1.0 / ax } else { ax };
        return if hx >= 0 {
            z
        } else if ix == 0x3ff00000 && whole == 0 {
            f64::NAN
        } else if whole == 1 {
            -z
        } else {
            z
        };
    }
    if hx < 0 && whole == 0 {
        return f64::NAN;
    }
    let sign = if hx < 0 && whole == 1 { -1.0 } else { 1.0 };
    if iy > 0x41e00000 {
        if iy > 0x43f00000 {
            return if ix <= 0x3fefffff {
                if hy < 0 { f64::INFINITY } else { 0.0 }
            } else if hy > 0 {
                f64::INFINITY
            } else {
                0.0
            };
        }
        if ix < 0x3fefffff {
            return if hy < 0 { sign * BIG * BIG } else { sign * SMALL * SMALL };
        }
        if ix > 0x3ff00000 {
            return if hy > 0 { sign * BIG * BIG } else { sign * SMALL * SMALL };
        }
        let t = ax - 1.0;
        let w = t * t * (0.5 - t * (0.3333333333333333 - t * 0.25));
        let u = 1.44269502162933349609 * t;
        let v = t * 1.92596299112661746887e-08 - w * 1.442695040888963387;
        let up = without_low(u + v);
        return finish(sign, up, v - (up - u), y);
    }
    let (up, down) = two_logarithm(ax, ix);
    finish(sign, up, down, y)
}
fn two_logarithm(from: f64, word: i32) -> (f64, f64) {
    let (mut ax, mut ix, mut n) = (from, word, 0);
    if ix < 0x00100000 {
        ax *= TWO_TO_53;
        n -= 53;
        ix = high(ax);
    }
    n += (ix >> 20) - 0x3ff;
    let j = ix & 0x000fffff;
    ix = j | 0x3ff00000;
    let upper = j > 0x3988e && j < 0xbb67a;
    if j >= 0xbb67a {
        n += 1;
        ix -= 0x00100000;
    }
    ax = with_high(ax, ix);
    let n = n as f64;
    let bp = if upper { 1.5 } else { 1.0 };
    let u = ax - bp;
    let v = 1.0 / (ax + bp);
    let ss = u * v;
    let sh = without_low(ss);
    let th = with_high(0.0, ((ix >> 1) | 0x20000000) + 0x00080000 + if upper { 1 << 18 } else { 0 });
    let tl = ax - (th - bp);
    let sl = v * (u - sh * th - sh * tl);
    let s2 = ss * ss;
    let r = s2
        * s2
        * (5.99999999999994648725e-01
            + s2 * (4.28571428578550184252e-01
                + s2 * (3.33333329818377432918e-01
                    + s2 * (2.72728123808534006489e-01
                        + s2 * (2.30660745775561754067e-01 + s2 * 2.06975017800338417784e-01)))))
        + sl * (sh + ss);
    let squared = sh * sh;
    let t2 = without_low(3.0 + squared + r);
    let rest = r - (t2 - 3.0 - squared);
    let a = sh * t2;
    let b = sl * t2 + rest * ss;
    let ph = without_low(a + b);
    let pl = b - (ph - a);
    let zh = 9.61796700954437255859e-01 * ph;
    let zl = -7.02846165095275826516e-09 * ph
        + pl * 9.61796693925975554329e-01
        + if upper { 1.35003920212974897128e-08 } else { 0.0 };
    let extra = if upper { 5.84962487220764160156e-01 } else { 0.0 };
    let up = without_low(zh + zl + extra + n);
    (up, zl - (up - n - extra - zh))
}
fn finish(sign: f64, t1: f64, t2: f64, y: f64) -> f64 {
    let y1 = without_low(y);
    let down = (y - y1) * t1 + y * t2;
    let mut up = y1 * t1;
    let z = down + up;
    let (j, i) = (high(z), low(z));
    let size = j & 0x7fffffff;
    if j >= 0x40900000 {
        if (j - 0x40900000) | i != 0 || down + 8.008566259537294e-17 > z - up {
            return sign * BIG * BIG;
        }
    } else if size >= 0x4090cc00 && (j.wrapping_sub(0xc090cc00u32 as i32) | i != 0 || down <= z - up) {
        return sign * SMALL * SMALL;
    }
    let mut n = 0;
    if size > 0x3fe00000 {
        let k = (size >> 20) - 0x3ff;
        n = j.wrapping_add(0x00100000 >> (k + 1));
        let k2 = ((n & 0x7fffffff) >> 20) - 0x3ff;
        let t = with_high(0.0, n & !(0x000fffff >> k2));
        n = ((n & 0x000fffff) | 0x00100000) >> (20 - k2);
        if j < 0 {
            n = -n;
        }
        up -= t;
    }
    let t = without_low(down + up);
    let u = t * 6.93147182464599609375e-01;
    let v = (down - (t - up)) * 6.93147180559945286227e-01 + t * -1.90465429995776804525e-09;
    let sum = u + v;
    let w = v - (sum - u);
    let square = sum * sum;
    let c = sum
        - square
            * (1.66666666666666019037e-01
                + square
                    * (-2.77777777770155933842e-03
                        + square
                            * (6.61375632143793436117e-05
                                + square * (-1.6533902205465252e-06 + square * 4.13813679705723846039e-08))));
    let r = sum * c / (c - 2.0) - (w + sum * w);
    let result = 1.0 - (r - sum);
    let top = high(result).wrapping_add(n << 20);
    sign * if top >> 20 <= 0 { scaled(result, n) } else { with_high(result, top) }
}

pub fn exponent(x: f64) -> f64 {
    if x.is_nan() {
        return x;
    }
    if x > 7.09782712893383973096e+02 {
        return f64::INFINITY;
    }
    if x < -7.45133219101941108420e+02 {
        return 0.0;
    }
    let size = x.abs();
    let (mut up, mut down, mut k, mut rest) = (0.0, 0.0, 0.0, x);
    if size > 0.34657359027997264 {
        k = if size < 1.0397207708399179 {
            if x < 0.0 { -1.0 } else { 1.0 }
        } else {
            (1.44269504088896338700 * x + if x < 0.0 { -0.5 } else { 0.5 }).trunc()
        };
        up = x - k * 6.93147180369123816490e-01;
        down = k * 1.90821492927058770002e-10;
        rest = up - down;
    } else if size < 3.725290298461914e-9 {
        return 1.0 + x;
    }
    let t = rest * rest;
    let c = rest
        - t * (1.66666666666666019037e-01
            + t * (-2.77777777770155933842e-03
                + t * (6.61375632143793436117e-05
                    + t * (-1.65339022054652515390e-06 + t * 4.13813679705723846039e-08))));
    if k == 0.0 {
        return 1.0 - (rest * c / (c - 2.0) - rest);
    }
    scaled(1.0 - (down - rest * c / (2.0 - c) - up), k as i32)
}
pub fn logarithm(x: f64) -> f64 {
    if x == 0.0 {
        return f64::NEG_INFINITY;
    }
    if x < 0.0 || x.is_nan() {
        return f64::NAN;
    }
    if x == f64::INFINITY {
        return x;
    }
    let tiny = x < 2.2250738585072014e-308;
    let from = if tiny { x * 18014398509481984.0 } else { x };
    let hx = high(from);
    let part = hx & 0x000fffff;
    let i = (part + 0x95f64) & 0x100000;
    let k = ((if tiny { -54 } else { 0 }) + (hx >> 20) - 1023 + (i >> 20)) as f64;
    let f = with_high(from, part | (i ^ 0x3ff00000)) - 1.0;
    let upper = k * 6.93147180369123816490e-01;
    let lower = k * 1.90821492927058770002e-10;
    if (0x000fffff & (2 + part)) < 3 {
        if f == 0.0 {
            return if k == 0.0 { 0.0 } else { upper + lower };
        }
        let r = f * f * (0.5 - 0.3333333333333333 * f);
        return if k == 0.0 { f - r } else { upper - (r - lower - f) };
    }
    let s = f / (2.0 + f);
    let z = s * s;
    let w = z * z;
    let t1 = w * (3.999999999940941908e-01 + w * (2.222219843214978396e-01 + w * 1.531383769920937332e-01));
    let t2 = z
        * (6.666666666666735130e-01
            + w * (2.857142874366239149e-01 + w * (1.818357216161805012e-01 + w * 1.479819860511658591e-01)));
    let r = t2 + t1;
    if (part - 0x6147a) | (0x6b851 - part) > 0 {
        let half = 0.5 * f * f;
        return if k == 0.0 { f - (half - s * (half + r)) } else { upper - (half - (s * (half + r) + lower) - f) };
    }
    if k == 0.0 { f - s * (f - r) } else { upper - (s * (f - r) - lower - f) }
}

pub fn logarithm10(x: f64) -> f64 {
    if x == 0.0 || x == f64::INFINITY || x < 0.0 || x.is_nan() {
        return logarithm(x);
    }
    let tiny = x < 2.2250738585072014e-308;
    let from = if tiny { x * 18014398509481984.0 } else { x };
    let hx = high(from);
    let k = (if tiny { -54 } else { 0 }) + (hx >> 20) - 1023;
    let i = i32::from(k < 0);
    let y = (k + i) as f64;
    let part = with_high(from, (hx & 0x000fffff) | ((0x3ff - i) << 20));
    let z = y * 3.69423907715893078616e-13 + 4.34294481903251816668e-01 * logarithm(part);
    z + y * 3.01029995663611771306e-01
}
pub fn largest(a: f64, b: f64) -> f64 {
    if a.is_nan() || b.is_nan() { f64::NAN } else { a.max(b) }
}
pub fn smallest(a: f64, b: f64) -> f64 {
    if a.is_nan() || b.is_nan() { f64::NAN } else { a.min(b) }
}

fn rounded_to(x: f64, places: usize) -> f64 {
    if x == 0.0 || !x.is_finite() {
        return x;
    }
    let text = format!("{:.27e}", x.abs());
    let bytes = text.as_bytes();
    let mut digits = [0u8; 32];
    let mut count = 0;
    let mut end = 0;
    for (i, &b) in bytes.iter().enumerate() {
        if b == b'e' {
            end = i + 1;
            break;
        }
        if b != b'.' {
            digits[count] = b - b'0';
            count += 1;
        }
    }
    let mut exponent: i32 = text[end..].parse().unwrap_or(0);
    let mut whole: u64 = 0;
    for &digit in &digits[..places] {
        whole = whole * 10 + digit as u64;
    }
    if digits[places] >= 5 {
        whole += 1;
    }
    exponent -= places as i32 - 1;
    let size = if exponent == 0 {
        whole as f64
    } else if (1..=22).contains(&exponent) && whole < 1 << 53 {
        whole as f64 * TENS[exponent as usize]
    } else if (-22..=-1).contains(&exponent) {
        whole as f64 / TENS[-exponent as usize]
    } else {
        format!("{whole}e{exponent}").parse().unwrap_or(f64::NAN)
    };
    if x < 0.0 { -size } else { size }
}
const TENS: [f64; 23] = [
    1e0, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14, 1e15, 1e16, 1e17, 1e18, 1e19, 1e20,
    1e21, 1e22,
];
pub fn digits15(x: f64) -> f64 {
    if x.trunc() == x && x.abs() < 1e15 {
        return x;
    }
    rounded_to(x, 15)
}
pub fn rounded15(x: f64, round: fn(f64) -> f64) -> f64 {
    let twice = (x * 2.0).abs();
    let away = (twice - (twice + 0.5).floor()).abs();
    if twice < 1e14 && away > 2e-14 * twice.max(1.0) { round(x) } else { round(digits15(x)) }
}
pub fn round_half(x: f64) -> f64 {
    let below = x.floor();
    if x - below >= 0.5 { below + 1.0 } else { below }
}
pub fn round_to(x: f64, digits: f64, round: fn(f64) -> f64) -> f64 {
    if x == 0.0 || !x.is_finite() {
        return x;
    }
    let whole = digits.trunc();
    let by = ten_to(whole.abs());
    let size = if whole >= 0.0 { x.abs() * by } else { x.abs() / by };
    if !size.is_finite() {
        return x;
    }
    let size = rounded15(size, round);
    let result = if whole >= 0.0 { size / by } else { size * by };
    if x < 0.0 { 0.0 - result } else { result }
}
fn ten_to(n: f64) -> f64 {
    let n = n.min(308.0) as usize;
    if n < TENS.len() { TENS[n] } else { format!("1e{n}").parse().unwrap_or(f64::INFINITY) }
}
pub fn raised(a: f64, b: f64) -> Result<f64, Failure> {
    if a == 0.0 && b == 0.0 {
        return Err(Failure::Number);
    }
    if a == 0.0 && b < 0.0 {
        return Err(Failure::Zero);
    }
    if a < 0.0 && b.trunc() != b {
        let root = round_half(1.0 / b);
        if root % 2.0 != 0.0 && (1.0 / b - root).abs() < 1e-12 {
            return Ok(-power(-a, b));
        }
    }
    let result = power(a, b);
    if result.is_finite() { Ok(result) } else { Err(Failure::Number) }
}
const SURELY_KEPT: f64 = 562949953421312.0;
fn place(x: f64) -> i64 {
    ((x.to_bits() >> 52) & 2047) as i64
}
pub fn leftover(a: f64, b: f64, result: f64) -> f64 {
    let larger = a.abs().max(b.abs());
    if result == 0.0 || result.abs() * SURELY_KEPT > larger || place(larger) - place(result) < 50 {
        result
    } else {
        0.0
    }
}
const LAST_OF_FIFTEEN: f64 = 1.1e-14;
pub fn apart(a: f64, b: f64) -> f64 {
    let gap = a - b;
    if gap == 0.0 || gap.abs() > a.abs().max(b.abs()) * LAST_OF_FIFTEEN { gap } else { digits15(a) - digits15(b) }
}
pub fn agree(a: f64, b: f64) -> bool {
    a == b
        || (a.is_nan() && b.is_nan())
        || (a != 0.0
            && b != 0.0
            && ((a - b).abs() <= 5e-15 * a.abs().max(b.abs())
                || ((a - b).abs() <= 1e-12 * a.abs().max(b.abs()) && same_digits(a, b))))
}
fn whole_digits(x: f64) -> Option<(i32, f64)> {
    let up = 13 - x.log10().floor() as i32;
    let power = TENS.get(up.unsigned_abs() as usize)?;
    let digits = if up < 0 { x / power } else { x * power };
    let (whole, rest) = (digits.floor(), digits.fract());
    let is_sure = (1e13..99_999_999_999_999.0).contains(&digits) && (rest - 0.5).abs() > 0.05;
    is_sure.then_some((up, if rest > 0.5 { whole + 1.0 } else { whole }))
}
fn same_digits(a: f64, b: f64) -> bool {
    match (whole_digits(a.abs()), whole_digits(b.abs())) {
        (Some(a), Some(b)) => a == b,
        _ => rounded_to(a, 14) == rounded_to(b, 14),
    }
}
