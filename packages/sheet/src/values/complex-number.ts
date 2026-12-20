import { digits15, exponent, logarithm, power } from '@office/core'
import type { ErrorValue, Scalar } from '../model/cell.ts'
import type { Desk } from './desk.ts'
import { eachValue } from './totals.ts'
import { failures, isFailure, type Value } from './value.ts'

interface Parts { readonly real: number; readonly imaginary: number; readonly suffix: string }
const realNumber = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/
function parsed(value: Scalar): Parts | ErrorValue {
  if (isFailure(value)) return value
  if (typeof value === 'boolean') return failures.value
  if (typeof value !== 'string') return { real: value ?? 0, imaginary: 0, suffix: '' }
  if (realNumber.test(value) && Number.isFinite(Number(value))) return { real: Number(value), imaginary: 0, suffix: '' }
  const suffix = value.at(-1)
  if (suffix !== 'i' && suffix !== 'j') return failures.number
  const body = value.slice(0, -1)
  let split = 0
  for (let i = 1; i < body.length; i++) {
    if ((body[i] === '+' || body[i] === '-') && body[i - 1] !== 'e' && body[i - 1] !== 'E') { split = i; break }
  }
  const left = split === 0 ? '0' : body.slice(0, split), right = body.slice(split)
  const factor = right === '' || right === '+' ? '1' : right === '-' ? '-1' : right
  if (!realNumber.test(left) || !realNumber.test(factor)) return failures.number
  const real = Number(left), imaginary = Number(factor)
  return Number.isFinite(real) && Number.isFinite(imaginary) ? { real, imaginary, suffix } : failures.number
}
const digits = (value: number): string => String(digits15(value)).replace('e', 'E')
export function written(real: number, imaginary: number, suffix = 'i'): string | ErrorValue {
  if (suffix !== 'i' && suffix !== 'j') return failures.value
  if (!Number.isFinite(real) || !Number.isFinite(imaginary)) return failures.number
  if (imaginary === 0) return digits(real)
  const sign = imaginary < 0 ? '-' : real === 0 ? '' : '+', size = Math.abs(imaginary)
  return (real === 0 ? '' : digits(real)) + sign + (size === 1 ? '' : digits(size)) + suffix
}
function magnitude(x: number, y: number): number | ErrorValue {
  const scale = Math.max(Math.abs(x), Math.abs(y))
  if (scale === 0) return 0
  const a = x / scale, b = y / scale, result = scale * Math.sqrt(a * a + b * b)
  return Number.isFinite(result) ? result : failures.number
}
function angle(x: number, y: number): number {
  const a = Math.abs(x), b = Math.abs(y), slope = Math.min(a, b) / Math.max(a, b)
  const nearDiagonal = slope > Math.sqrt(2) - 1, t = nearDiagonal ? (slope - 1) / (slope + 1) : slope
  let series = 0
  for (let odd = 43; odd >= 1; odd -= 2) series = 1 / odd - t * t * series
  const acute = (nearDiagonal ? Math.PI / 4 : 0) + t * series
  const first = a < b ? Math.PI / 2 - acute : acute, upper = x < 0 ? Math.PI - first : first
  return y < 0 ? -upper : upper
}
export function component(value: Scalar, take: 'real' | 'imaginary' | 'absolute' | 'conjugate' | 'angle'): Scalar {
  const z = parsed(value)
  if ('error' in z) return z
  const { real, imaginary, suffix } = z
  switch (take) {
    case 'real': case 'imaginary': return z[take]
    case 'absolute': return magnitude(real, imaginary)
    case 'angle': return real === 0 && imaginary === 0 ? failures.zero : angle(real, imaginary)
    case 'conjugate': return written(real, -imaginary, suffix === '' ? 'i' : suffix)
  }
}
export function combine(desk: Desk, inputs: readonly Value[], operation: 'sum' | 'product' | 'subtract' | 'divide'): Scalar {
  let real = operation === 'product' ? 1 : 0, imaginary = 0, suffix = '', count = 0
  for (const input of inputs) {
    const problem = eachValue(desk, input, (value, inside) => {
      if (inside && value === null) return undefined
      const z = parsed(value)
      if ('error' in z) return z
      if (suffix !== '' && z.suffix !== '' && z.suffix !== suffix) return failures.number
      suffix ||= z.suffix
      const { real: x, imaginary: y } = z
      if (count++ === 0) { real = x; imaginary = y; return undefined }
      switch (operation) {
        case 'sum': real += x; imaginary += y; break
        case 'subtract': real -= x; imaginary -= y; break
        case 'product': [real, imaginary] = [real * x - imaginary * y, real * y + imaginary * x]; break
        case 'divide': {
          const quotient = divided(real, imaginary, x, y)
          if (quotient === undefined) return failures.number
          real = quotient[0]
          imaginary = quotient[1]
        }
      }
      return undefined
    })
    if (problem !== undefined) return problem
  }
  return written(real, imaginary, suffix === '' ? 'i' : suffix)
}

type Pair = readonly [number, number]
function divided(real: number, imaginary: number, x: number, y: number): Pair | undefined {
  const scale = Math.max(Math.abs(x), Math.abs(y))
  if (scale === 0) return undefined
  const a = x / scale, b = y / scale, denominator = a * a + b * b, r = real / scale, i = imaginary / scale
  return [(r * a + i * b) / denominator, (i * a - r * b) / denominator]
}
function circle(desk: Desk, radians: number): Pair {
  if (Math.abs(radians) > 1_000_000) return desk.onlyExcelKnows()
  const quarter = Math.round(radians / (Math.PI / 2))
  const x = radians - quarter * 1.5707963267341256 - quarter * 6.077100506506192e-11, squared = x * x
  let sine = 1, cosine = 1
  for (let n = 20; n >= 2; n -= 2) {
    sine = 1 - squared * sine / (n * (n + 1))
    cosine = 1 - squared * cosine / (n * (n - 1))
  }
  sine *= x
  switch ((quarter % 4 + 4) % 4) {
    case 1: return [-sine, cosine]
    case 2: return [-cosine, -sine]
    case 3: return [sine, -cosine]
    default: return [cosine, sine]
  }
}
function naturalPower(x: number, y: number, by: number): Pair {
  let r = 1, i = 0
  for (let n = by; n > 0; n = Math.floor(n / 2)) {
    if (n % 2 === 1) [r, i] = [r * x - i * y, r * y + i * x]
    const next = x * x - y * y
    y = 2 * x * y
    x = next
  }
  return [r, i]
}
type Transform = 'sqrt' | 'ln' | 'log10' | 'log2' | 'power' | 'exp' | 'sin' | 'cos' | 'sinh' | 'cosh' | 'tan' | 'cot' | 'sec' | 'csc' | 'sech' | 'csch'
export function transformed(desk: Desk, value: Scalar, op: Transform, by = 1): Scalar {
  const z = parsed(value)
  if ('error' in z) return z
  const { real: x, imaginary: y, suffix } = z, unit = suffix === '' ? 'i' : suffix
  const result = (pair: Pair | undefined): Scalar => pair === undefined ? failures.number : written(pair[0], pair[1], unit)
  switch (op) {
    case 'sin': case 'sinh': case 'cos': case 'cosh': case 'tan': case 'cot': case 'sec': case 'sech': case 'csc': case 'csch': break
    case 'sqrt': case 'power': {
      if (x === 0 && y === 0) return op === 'sqrt' || by > 0 ? '0' : failures.number
      if (op === 'power' && Number.isSafeInteger(by)) {
        const base = by < 0 ? divided(1, 0, x, y) : [x, y] as const
        return base === undefined ? failures.number : result(naturalPower(base[0], base[1], Math.abs(by)))
      }
      const size = magnitude(x, y)
      if (typeof size !== 'number') return size
      if (op === 'sqrt' || by === 0.5) {
        const large = Math.sqrt(size) * Math.sqrt((1 + Math.abs(x) / size) / 2), small = Math.abs(y) / (2 * large)
        return written(x < 0 ? small : large, (y < 0 ? -1 : 1) * (x < 0 ? large : small), unit)
      }
      const radius = power(size, by), [c, s] = circle(desk, by * angle(x, y))
      return written(radius * c, radius * s, unit)
    }
    case 'ln': case 'log2': case 'log10': {
      const size = magnitude(x, y)
      if (typeof size !== 'number' || size === 0) return failures.number
      const base = op === 'ln' ? 1 : logarithm(op === 'log2' ? 2 : 10)
      return written(logarithm(size) / base, angle(x, y) / base, unit)
    }
    case 'exp': {
      const [c, s] = circle(desk, y), radius = exponent(x)
      return written(radius * c, radius * s, unit)
    }
  }
  const hyperbolic = op === 'sinh' || op === 'cosh' || op === 'sech' || op === 'csch'
  const [c, s] = circle(desk, hyperbolic ? y : x), t = hyperbolic ? x : y, decay = exponent(-Math.abs(t))
  const ch = (1 + decay * decay) / 2
  const sh = Math.abs(t) < 0.001 ? t * (1 + t * t * (1 / 6 + t * t / 120)) * decay : Math.sign(t) * (1 - decay * decay) / 2
  const sine: Pair = hyperbolic ? [c * sh, s * ch] : [s * ch, c * sh]
  const cosine: Pair = [c * ch, (hyperbolic ? 1 : -1) * s * sh]
  switch (op) {
    case 'sin': case 'sinh': return written(sine[0] / decay, sine[1] / decay, unit)
    case 'cos': case 'cosh': return written(cosine[0] / decay, cosine[1] / decay, unit)
    case 'tan': return result(divided(...sine, ...cosine))
    case 'cot': return result(divided(...cosine, ...sine))
    case 'sec': case 'sech': return result(divided(decay, 0, ...cosine))
    case 'csc': case 'csch': return result(divided(decay, 0, ...sine))
  }
}
