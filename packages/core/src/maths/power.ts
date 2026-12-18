/*! Follows e_pow.c of fdlibm. Copyright (C) 1993 by Sun Microsystems, Inc. All rights reserved. Permission to use, copy, modify, and distribute this software is freely granted, provided that this notice is preserved. SPDX-License-Identifier: SunPro */
import { mostWhole, wholePower } from './whole-power.ts'
import { Words } from './words.ts'

const twoTo53 = 9007199254740992, big = 1e300, small = 1e-300
const root = (x: number): number => x * x

export function power(x: number, y: number): number {
  if (y === 0) return 1
  if (Number.isNaN(x) || Number.isNaN(y)) return Number.NaN
  const exact = Number.isInteger(y) && Math.abs(y) <= mostWhole && Number.isFinite(x) && x !== 0 ? wholePower(x, y) : undefined
  if (exact !== undefined) return exact
  const words = new Words(), hx = words.high(x), hy = words.high(y), ly = words.low(y), lx = words.low(x), ix = hx & 0x7fffffff, iy = hy & 0x7fffffff
  let whole = 0
  if (hx < 0) {
    if (iy >= 0x43400000) whole = 2
    else if (iy >= 0x3ff00000) {
      const k = (iy >> 20) - 0x3ff
      if (k > 20) { const j = ly >>> (52 - k); if (j << (52 - k) === ly) whole = 2 - (j & 1) }
      else if (ly === 0) { const j = iy >> (20 - k); if (j << (20 - k) === iy) whole = 2 - (j & 1) }
    }
  }
  if (!Number.isFinite(y)) return ix === 0x3ff00000 && lx === 0 ? Number.NaN : ix >= 0x3ff00000 ? (hy >= 0 ? y : 0) : hy < 0 ? -y : 0
  if (Math.abs(y) === 1) return hy < 0 ? 1 / x : x
  if (hy === 0x40000000 && ly === 0) return root(x)
  if (hy === 0x3fe00000 && ly === 0 && hx >= 0) return Math.sqrt(x)
  const ax = Math.abs(x)
  if (lx === 0 && (ix === 0x7ff00000 || ix === 0 || ix === 0x3ff00000)) {
    const z = hy < 0 ? 1 / ax : ax
    if (hx >= 0) return z
    return ix === 0x3ff00000 && whole === 0 ? Number.NaN : whole === 1 ? -z : z
  }
  if (hx < 0 && whole === 0) return Number.NaN
  const sign = hx < 0 && whole === 1 ? -1 : 1
  if (iy > 0x41e00000) {
    if (iy > 0x43f00000) return ix <= 0x3fefffff ? (hy < 0 ? Number.POSITIVE_INFINITY : 0) : hy > 0 ? Number.POSITIVE_INFINITY : 0
    if (ix < 0x3fefffff) return hy < 0 ? sign * big * big : sign * small * small
    if (ix > 0x3ff00000) return hy > 0 ? sign * big * big : sign * small * small
    const t = ax - 1, w = t * t * (0.5 - t * (0.3333333333333333 - t * 0.25)), u = 1.44269502162933349609 * t, v = t * 1.92596299112661746887e-08 - w * 1.442695040888963387
    const high = words.withoutLow(u + v)
    return finish(words, sign, high, v - (high - u), y)
  }
  const { high, low } = logarithm(words, ax, ix)
  return finish(words, sign, high, low, y)
}
function logarithm(words: Words, from: number, word: number): { readonly high: number; readonly low: number } {
  let ax = from, ix = word, n = 0
  if (ix < 0x00100000) { ax *= twoTo53; n -= 53; ix = words.high(ax) }
  n += (ix >> 20) - 0x3ff
  const j = ix & 0x000fffff
  ix = j | 0x3ff00000
  const upper = j > 0x3988e && j < 0xbb67a
  if (j >= 0xbb67a) { n += 1; ix -= 0x00100000 }
  ax = words.withHigh(ax, ix)
  const bp = upper ? 1.5 : 1, u = ax - bp, v = 1 / (ax + bp), ss = u * v, sh = words.withoutLow(ss)
  const th = words.withHigh(0, ((ix >> 1) | 0x20000000) + 0x00080000 + (upper ? 1 << 18 : 0)), tl = ax - (th - bp), sl = v * (u - sh * th - sh * tl)
  const s2 = ss * ss
  const r = s2 * s2 * (5.99999999999994648725e-01 + s2 * (4.28571428578550184252e-01 + s2 * (3.33333329818377432918e-01 + s2 * (2.72728123808534006489e-01 + s2 * (2.30660745775561754067e-01 + s2 * 2.06975017800338417784e-01))))) + sl * (sh + ss)
  const squared = sh * sh, t2 = words.withoutLow(3 + squared + r), rest = r - (t2 - 3 - squared)
  const a = sh * t2, b = sl * t2 + rest * ss, ph = words.withoutLow(a + b), pl = b - (ph - a)
  const zh = 9.61796700954437255859e-01 * ph, zl = -7.02846165095275826516e-09 * ph + pl * 9.61796693925975554329e-01 + (upper ? 1.35003920212974897128e-08 : 0)
  const extra = upper ? 5.84962487220764160156e-01 : 0, high = words.withoutLow(zh + zl + extra + n)
  return { high, low: zl - (high - n - extra - zh) }
}
function finish(words: Words, sign: number, t1: number, t2: number, y: number): number {
  const y1 = words.withoutLow(y), low = (y - y1) * t1 + y * t2
  let high = y1 * t1
  const z = low + high, j = words.high(z), i = words.low(z), size = j & 0x7fffffff
  if (j >= 0x40900000) { if ((j - 0x40900000 | i) !== 0 || low + 8.008566259537294e-17 > z - high) return sign * big * big }
  else if (size >= 0x4090cc00 && ((j - (0xc090cc00 | 0) | i) !== 0 || low <= z - high)) return sign * small * small
  let n = 0
  if (size > 0x3fe00000) {
    const k = (size >> 20) - 0x3ff
    n = j + (0x00100000 >> (k + 1))
    const k2 = ((n & 0x7fffffff) >> 20) - 0x3ff, t = words.withHigh(0, n & ~(0x000fffff >> k2))
    n = (n & 0x000fffff | 0x00100000) >> (20 - k2)
    if (j < 0) n = -n
    high -= t
  }
  const t = words.withoutLow(low + high), u = t * 6.93147182464599609375e-01, v = (low - (t - high)) * 6.93147180559945286227e-01 + t * -1.90465429995776804525e-09
  const sum = u + v, w = v - (sum - u), square = sum * sum
  const c = sum - square * (1.66666666666666019037e-01 + square * (-2.77777777770155933842e-03 + square * (6.61375632143793436117e-05 + square * (-1.6533902205465252e-06 + square * 4.13813679705723846039e-08))))
  const r = sum * c / (c - 2) - (w + sum * w), result = 1 - (r - sum), top = words.high(result) + (n << 20)
  return sign * (top >> 20 <= 0 ? words.scaled(result, n) : words.withHigh(result, top))
}
