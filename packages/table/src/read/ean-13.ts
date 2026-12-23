import { refuse } from '@office/core'
import { barcode } from '../model/scalar.ts'

const widths: readonly string[] = ['3211', '2221', '2122', '1411', '1132', '1231', '1114', '1312', '1213', '3112']
const parity: readonly string[] = [
  'LLLLLL',
  'LLGLGG',
  'LLGGLG',
  'LLGGGL',
  'LGLLGG',
  'LGGLLG',
  'LGGGLL',
  'LGLGLG',
  'LGLGGL',
  'LGGLGL',
]
const total = (runs: readonly number[]) => runs.reduce((sum, width) => sum + width, 0)
function read(runs: readonly number[], start: number) {
  const unit = total(runs.slice(start, start + 3)) / 3
  if (unit < 1 || (runs[start - 1] ?? 0) < unit * 5 || (runs[start + 59] ?? 0) < unit * 5) return undefined
  const guard = (offset: number, length: number) =>
    runs.slice(start + offset, start + offset + length).every((n) => Math.abs(n / unit - 1) <= 0.5)
  if (!guard(0, 3) || !guard(27, 5) || !guard(56, 3)) return undefined
  let digits = '',
    pattern = ''
  for (let i = 0; i < 12; i++) {
    const offset = start + (i < 6 ? 3 : 8) + 4 * i
    const bars = runs.slice(offset, offset + 4)
    const step = total(bars) / 7
    if (step < unit * 0.6 || step > unit * 1.5) return undefined
    const normalized = bars.map((n) => Math.round(n / step))
    let digit = widths.indexOf(normalized.join(''))
    if (i < 6) {
      if (digit === -1) {
        digit = widths.indexOf(normalized.reverse().join(''))
        pattern += 'G'
      } else pattern += 'L'
    }
    if (digit === -1) return undefined
    digits += String(digit)
  }
  const first = parity.indexOf(pattern)
  return first === -1 ? undefined : barcode(String(first) + digits)
}
function line(brightness: readonly number[], accept: (code: string) => void) {
  const low = Math.min(...brightness),
    high = Math.max(...brightness)
  if (high - low < 40) return
  const threshold = (low + high) / 2
  const runs: number[] = []
  let dark = false,
    count = 0
  for (const value of brightness) {
    if (value < threshold !== dark) {
      runs.push(count)
      count = 0
      dark = !dark
    }
    count++
  }
  runs.push(count)
  if (dark) runs.push(0)
  const found = new Set<string>()
  for (let pass = 0; pass < 2; pass++) {
    for (let i = 1; i + 59 < runs.length; i += 2) {
      const value = read(runs, i)
      if (value !== undefined) found.add(value)
    }
    runs.reverse()
  }
  for (const value of found) accept(value)
}
export function scanEan13({
  width,
  height,
  data,
}: {
  readonly width: number
  readonly height: number
  readonly data: Uint8ClampedArray
}) {
  const seen = new Map<string, number>()
  const accept = (code: string) => seen.set(code, (seen.get(code) ?? 0) + 1)
  const brightness = (x: number, y: number) => {
    const i = 4 * (y * width + x)
    return ((data[i] ?? 0) + 2 * (data[i + 1] ?? 0) + (data[i + 2] ?? 0)) / 4
  }
  const sample = (across: number, down: number, pixel: (x: number, y: number) => number) => {
    if (across < 95) return
    const step = Math.max(1, Math.ceil(down / 64))
    for (let y = Math.floor(step / 2); y < down; y += step)
      line(
        Array.from({ length: across }, (_, x) => pixel(x, y)),
        accept,
      )
  }
  sample(width, height, brightness)
  sample(height, width, (y, x) => brightness(x, y))
  if (seen.size > 1) return refuse('invalid', 'Choose a picture with one code.')
  for (const [code, count] of seen) if (count >= 2) return code
  return refuse('invalid', 'No valid EAN-13 found. Try a closer picture or type the digits.')
}
