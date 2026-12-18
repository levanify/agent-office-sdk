const mostDigits = 308
const tenTo = (n: number): number => Number(`1e${Math.min(n, mostDigits)}`)
export const digits15 = (x: number): number => Number(x.toPrecision(15))
export const withoutNoise = <Value>(value: Value): Value | number => (typeof value === 'number' ? digits15(value) : value)
export function roundTo(x: number, digits: number, round: (size: number) => number): number {
  if (x === 0 || !Number.isFinite(x)) return x
  const whole = Math.trunc(digits), by = tenTo(Math.abs(whole)), scaled = whole >= 0 ? Math.abs(x) * by : Math.abs(x) / by
  if (!Number.isFinite(scaled)) return x
  const size = round(digits15(scaled)), result = whole >= 0 ? size / by : size * by
  return x < 0 ? 0 - result : result
}
export const roundHalf = (x: number, digits = 0): number => roundTo(x, digits, Math.round)
