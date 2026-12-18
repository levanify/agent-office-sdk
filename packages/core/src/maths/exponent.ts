/*! Follows e_exp.c, e_log.c and e_log10.c of fdlibm. Copyright (C) 1993 by Sun Microsystems, Inc. All rights reserved. Permission to use, copy, modify, and distribute this software is freely granted, provided that this notice is preserved. SPDX-License-Identifier: SunPro */
import { Words } from './words.ts'

export function exponent(x: number): number {
  if (Number.isNaN(x)) return x
  if (x > 7.09782712893383973096e+02) return Number.POSITIVE_INFINITY
  if (x < -7.45133219101941108420e+02) return 0
  const size = Math.abs(x)
  let high = 0, low = 0, k = 0, rest = x
  if (size > 0.34657359027997264) {
    k = size < 1.0397207708399179 ? (x < 0 ? -1 : 1) : Math.trunc(1.44269504088896338700 * x + (x < 0 ? -0.5 : 0.5))
    high = x - k * 6.93147180369123816490e-01
    low = k * 1.90821492927058770002e-10
    rest = high - low
  } else if (size < 3.725290298461914e-9) return 1 + x
  const t = rest * rest, c = rest - t * (1.66666666666666019037e-01 + t * (-2.77777777770155933842e-03 + t * (6.61375632143793436117e-05 + t * (-1.65339022054652515390e-06 + t * 4.13813679705723846039e-08))))
  if (k === 0) return 1 - (rest * c / (c - 2) - rest)
  return new Words().scaled(1 - (low - rest * c / (2 - c) - high), k)
}
export function logarithm(x: number): number {
  if (x === 0) return Number.NEGATIVE_INFINITY
  if (x < 0 || Number.isNaN(x)) return Number.NaN
  if (x === Number.POSITIVE_INFINITY) return x
  const words = new Words(), tiny = x < 2.2250738585072014e-308, from = tiny ? x * 18014398509481984 : x, hx = words.high(from), part = hx & 0x000fffff, i = part + 0x95f64 & 0x100000
  const k = (tiny ? -54 : 0) + (hx >> 20) - 1023 + (i >> 20), f = words.withHigh(from, part | (i ^ 0x3ff00000)) - 1, upper = k * 6.93147180369123816490e-01, lower = k * 1.90821492927058770002e-10
  if ((0x000fffff & 2 + part) < 3) {
    if (f === 0) return k === 0 ? 0 : upper + lower
    const r = f * f * (0.5 - 0.3333333333333333 * f)
    return k === 0 ? f - r : upper - (r - lower - f)
  }
  const s = f / (2 + f), z = s * s, w = z * z
  const t1 = w * (3.999999999940941908e-01 + w * (2.222219843214978396e-01 + w * 1.531383769920937332e-01)), t2 = z * (6.666666666666735130e-01 + w * (2.857142874366239149e-01 + w * (1.818357216161805012e-01 + w * 1.479819860511658591e-01))), r = t2 + t1
  if ((part - 0x6147a | 0x6b851 - part) > 0) {
    const half = 0.5 * f * f
    return k === 0 ? f - (half - s * (half + r)) : upper - (half - (s * (half + r) + lower) - f)
  }
  return k === 0 ? f - s * (f - r) : upper - (s * (f - r) - lower - f)
}
export function logarithm10(x: number): number {
  if (!(x > 0) || x === Number.POSITIVE_INFINITY) return x === 0 ? Number.NEGATIVE_INFINITY : x === Number.POSITIVE_INFINITY ? x : Number.NaN
  const words = new Words(), tiny = x < 2.2250738585072014e-308, from = tiny ? x * 18014398509481984 : x, hx = words.high(from)
  const k = (tiny ? -54 : 0) + (hx >> 20) - 1023, i = k < 0 ? 1 : 0, y = k + i, z = y * 3.69423907715893078616e-13 + 4.34294481903251816668e-01 * logarithm(words.withHigh(from, hx & 0x000fffff | (0x3ff - i) << 20))
  return z + y * 3.01029995663611771306e-01
}
