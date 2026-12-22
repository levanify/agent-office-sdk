import { unitCircle } from './unit-circle.ts'
import { scaledHyperbolic } from './hyperbolic.ts'
import { angle } from './angle.ts'
import { digits15, exponent, logarithm, power } from '@office/core'
import type { ErrorValue, Scalar } from '../model/cell.ts'
import type { Desk } from './desk.ts'
import { eachValue } from './totals.ts'
import { failures, isFailure, type Value } from './value.ts'

interface Parts {
  readonly real: number
  readonly imaginary: number
  readonly suffix: string
}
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
    if ((body[i] === '+' || body[i] === '-') && body[i - 1] !== 'e' && body[i - 1] !== 'E') {
      split = i
      break
    }
  }
  const left = split === 0 ? '0' : body.slice(0, split),
    right = body.slice(split)
  const factor = right === '' || right === '+' ? '1' : right === '-' ? '-1' : right
  if (!realNumber.test(left) || !realNumber.test(factor)) return failures.number
  const real = Number(left),
    imaginary = Number(factor)
  return Number.isFinite(real) && Number.isFinite(imaginary) ? { real, imaginary, suffix } : failures.number
}
const digits = (value: number): string => String(digits15(value)).replace('e', 'E')
export function written(real: number, imaginary: number, suffix = 'i'): string | ErrorValue {
  if (suffix !== 'i' && suffix !== 'j') return failures.value
  if (!Number.isFinite(real) || !Number.isFinite(imaginary)) return failures.number
  if (imaginary === 0) return digits(real)
  const sign = imaginary < 0 ? '-' : real === 0 ? '' : '+',
    size = Math.abs(imaginary)
  return (real === 0 ? '' : digits(real)) + sign + (size === 1 ? '' : digits(size)) + suffix
}
function modulus(x: number, y: number) {
  const scale = Math.max(Math.abs(x), Math.abs(y))
  if (scale === 0) return { scale, ratio: 0, size: 0 }
  const a = x / scale,
    b = y / scale,
    ratio = Math.sqrt(a * a + b * b)
  return { scale, ratio, size: scale * ratio }
}
function logModulus({ size, scale, ratio }: ReturnType<typeof modulus>): number {
  return Number.isFinite(size) ? logarithm(size) : logarithm(scale) + logarithm(ratio)
}
export function component(value: Scalar, take: 'real' | 'imaginary' | 'absolute' | 'conjugate' | 'angle'): Scalar {
  const z = parsed(value)
  if ('error' in z) return z
  const { real, imaginary, suffix } = z
  switch (take) {
    case 'real':
    case 'imaginary':
      return z[take]
    case 'absolute': {
      const { size } = modulus(real, imaginary)
      return Number.isFinite(size) ? size : failures.number
    }
    case 'angle':
      return real === 0 && imaginary === 0 ? failures.zero : angle(real, imaginary)
    case 'conjugate':
      return written(real, -imaginary, suffix === '' ? 'i' : suffix)
  }
}
const twoTo512 = 1.3407807929942597e154
const safeFactor = twoTo512 / 4
function boundedPair(real: number, imaginary: number): readonly [number, number, number] {
  let shift = 0
  let largest = Math.max(Math.abs(real), Math.abs(imaginary))
  if (largest === 0) return [0, 0, 0]
  while (largest > safeFactor) {
    largest /= twoTo512
    real /= twoTo512
    imaginary /= twoTo512
    shift++
  }
  while (largest < 1 / safeFactor) {
    largest *= twoTo512
    real *= twoTo512
    imaginary *= twoTo512
    shift--
  }
  return [real, imaginary, shift]
}
function restoreScale(value: number, shift: number): number {
  while (shift !== 0 && value !== 0 && Number.isFinite(value)) {
    value = shift > 0 ? value * twoTo512 : value / twoTo512
    shift -= Math.sign(shift)
  }
  return value
}
export function combine(
  desk: Desk,
  inputs: readonly Value[],
  operation: 'sum' | 'product' | 'subtract' | 'divide',
): Scalar {
  let real = operation === 'product' ? 1 : 0,
    imaginary = 0,
    suffix = '',
    count = 0,
    shift = 0
  for (const input of inputs) {
    const problem = eachValue(desk, input, (value, inside) => {
      if (inside && value === null) return undefined
      const z = parsed(value)
      if ('error' in z) return z
      if (suffix !== '' && z.suffix !== '' && z.suffix !== suffix) return failures.number
      suffix ||= z.suffix
      const { real: x, imaginary: y } = z
      if (count++ === 0) {
        real = x
        imaginary = y
        return undefined
      }
      switch (operation) {
        case 'sum':
          real += x
          imaginary += y
          break
        case 'subtract':
          real -= x
          imaginary -= y
          break
        case 'product': {
          const bound = Math.max(Math.abs(real), Math.abs(imaginary)) * Math.max(Math.abs(x), Math.abs(y))
          if (bound > Number.MAX_VALUE / 2 || bound < 1 / Number.MAX_VALUE) {
            const [a, b, left] = boundedPair(real, imaginary),
              [c, d, right] = boundedPair(x, y)
            shift += left + right
            real = a * c - b * d
            imaginary = a * d + b * c
          } else [real, imaginary] = [real * x - imaginary * y, real * y + imaginary * x]
          break
        }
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
  return written(restoreScale(real, shift), restoreScale(imaginary, shift), suffix === '' ? 'i' : suffix)
}

type Pair = readonly [number, number]
function divided(real: number, imaginary: number, x: number, y: number): Pair | undefined {
  const scale = Math.max(Math.abs(x), Math.abs(y))
  if (scale === 0) return undefined
  const a = x / scale,
    b = y / scale,
    denominator = a * a + b * b
  const factor = Math.max(Math.abs(real), Math.abs(imaginary)) / scale > Number.MAX_VALUE / 2 ? 4 : 1,
    r = real / factor / scale,
    i = imaginary / factor / scale
  return [((r * a + i * b) / denominator) * factor, ((i * a - r * b) / denominator) * factor]
}
function circle(desk: Desk, radians: number): Pair {
  if (Math.abs(radians) > 1_000_000) return desk.onlyExcelKnows()
  return unitCircle(radians)
}
function naturalPower(x: number, y: number, by: number): Pair {
  let r = 1,
    i = 0
  for (let n = by; n > 0; n = Math.floor(n / 2)) {
    if (n % 2 === 1) [r, i] = [r * x - i * y, r * y + i * x]
    const next = x * x - y * y
    y = 2 * x * y
    x = next
  }
  return [r, i]
}
type Transform =
  | 'sqrt'
  | 'log'
  | 'ln'
  | 'log10'
  | 'log2'
  | 'power'
  | 'exp'
  | 'sin'
  | 'cos'
  | 'sinh'
  | 'cosh'
  | 'tan'
  | 'tanh'
  | 'cot'
  | 'coth'
  | 'sec'
  | 'csc'
  | 'sech'
  | 'csch'
export function transformed(desk: Desk, value: Scalar, op: Transform, by = 1): Scalar {
  const z = parsed(value)
  if ('error' in z) return z
  const { real: x, imaginary: y, suffix } = z,
    unit = suffix === '' ? 'i' : suffix
  const result = (pair: Pair | undefined): Scalar =>
    pair === undefined ? failures.number : written(pair[0], pair[1], unit)
  switch (op) {
    case 'sin':
    case 'sinh':
    case 'cos':
    case 'cosh':
    case 'tan':
    case 'tanh':
    case 'cot':
    case 'coth':
    case 'sec':
    case 'sech':
    case 'csc':
    case 'csch':
      break
    case 'sqrt':
    case 'power': {
      if (x === 0 && y === 0) return op === 'sqrt' || by > 0 ? '0' : failures.number
      if (op === 'power' && Number.isSafeInteger(by)) {
        const base = by < 0 ? divided(1, 0, x, y) : ([x, y] as const)
        return base === undefined ? failures.number : result(naturalPower(base[0], base[1], Math.abs(by)))
      }
      const length = modulus(x, y)
      const { size, scale, ratio } = length
      if (op === 'sqrt' || by === 0.5) {
        const large = Math.sqrt(scale) * Math.sqrt((ratio + Math.abs(x) / scale) / 2),
          small = Math.abs(y) / (2 * large)
        return written(x < 0 ? small : large, (y < 0 ? -1 : 1) * (x < 0 ? large : small), unit)
      }
      const radius = Number.isFinite(size) ? power(size, by) : exponent(logModulus(length) * by),
        [c, s] = circle(desk, by * angle(x, y))
      return written(radius * c, radius * s, unit)
    }
    case 'ln':
    case 'log':
    case 'log2':
    case 'log10': {
      if (op === 'log' && by <= 0) return failures.number
      if (op === 'log' && by === 1) return failures.zero
      const length = modulus(x, y)
      if (length.size === 0) return failures.number
      const base = op === 'ln' ? 1 : logarithm(op === 'log' ? by : op === 'log2' ? 2 : 10)
      return written(logModulus(length) / base, angle(x, y) / base, unit)
    }
    case 'exp': {
      const [c, s] = circle(desk, y),
        radius = exponent(x)
      return written(radius * c, radius * s, unit)
    }
  }
  const hyperbolic = op === 'sinh' || op === 'cosh' || op === 'sech' || op === 'csch' || op === 'tanh' || op === 'coth'
  const [c, s] = circle(desk, hyperbolic ? y : x)
  const { sh, ch, decay } = scaledHyperbolic(hyperbolic ? x : y)
  const sine: Pair = hyperbolic ? [c * sh, s * ch] : [s * ch, c * sh]
  const cosine: Pair = [c * ch, (hyperbolic ? 1 : -1) * s * sh]
  switch (op) {
    case 'sin':
    case 'sinh':
      return written(sine[0] / decay, sine[1] / decay, unit)
    case 'cos':
    case 'cosh':
      return written(cosine[0] / decay, cosine[1] / decay, unit)
    case 'tan':
    case 'tanh':
      return result(divided(...sine, ...cosine))
    case 'cot':
    case 'coth':
      return result(divided(...cosine, ...sine))
    case 'sec':
    case 'sech':
      return result(divided(decay, 0, ...cosine))
    case 'csc':
    case 'csch':
      return result(divided(decay, 0, ...sine))
  }
}
