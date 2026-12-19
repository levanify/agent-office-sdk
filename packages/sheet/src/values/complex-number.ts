import { digits15 } from '@office/core'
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
          const scale = Math.max(Math.abs(x), Math.abs(y))
          if (scale === 0) return failures.number
          const a = x / scale, b = y / scale, denominator = a * a + b * b, r = real / scale, i = imaginary / scale
          real = (r * a + i * b) / denominator
          imaginary = (i * a - r * b) / denominator
        }
      }
      return undefined
    })
    if (problem !== undefined) return problem
  }
  return written(real, imaginary, suffix === '' ? 'i' : suffix)
}
