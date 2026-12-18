export const mostWhole = 1024
const splitter = 134217729
export function wholePower(x: number, n: number): number | undefined {
  let baseHigh = Math.abs(x), baseLow = 0, high = 1, low = 0
  for (let left = Math.abs(n); ;) {
    if ((left & 1) === 1) {
      const product = high * baseHigh, error = lost(high, baseHigh, product) + (high * baseLow + low * baseHigh)
      high = product + error
      low = error - (high - product)
    }
    left >>= 1
    if (left === 0) break
    const square = baseHigh * baseHigh, error = lost(baseHigh, baseHigh, square) + 2 * baseHigh * baseLow
    baseHigh = square + error
    baseLow = error - (baseHigh - square)
  }
  if (!(high > 1e-280 && high < 1e280) || !(baseHigh > 1e-280 && baseHigh < 1e280)) return undefined
  const sign = x < 0 && (n & 1) !== 0 ? -1 : 1
  if (n > 0) return sign * high
  const q = 1 / high, product = q * high
  return sign * (q + q * (1 - product - lost(q, high, product) - q * low))
}
function lost(a: number, b: number, product: number): number {
  const p = splitter * a, q = splitter * b, aHigh = p - (p - a), bHigh = q - (q - b), aLow = a - aHigh, bLow = b - bHigh
  return aLow * bLow - (product - aHigh * bHigh - aLow * bHigh - aHigh * bLow)
}
