import { dayOf, daysInMonth, serialFor } from '../values/dates.ts'
import type { Scalar } from '../model/cell.ts'

export type SeriesKind = 'number' | 'date'
export interface Seed {
  readonly value: Scalar
  readonly kind: SeriesKind
}
const lists: readonly (readonly string[])[] = [
  [
    'January',
    'February',
    'March',
    'April',
    'May',
    'June',
    'July',
    'August',
    'September',
    'October',
    'November',
    'December',
  ],
  ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
  ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'],
  ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'],
]
const clean = (n: number): number => Number(n.toPrecision(15))
const round = (n: number, size: number): number => ((n % size) + size) % size
export type Next = (step: number) => Scalar

export function seriesFrom(seeds: readonly Seed[], date1904: boolean, alone: 1 | -1): Next | undefined {
  const [first] = seeds
  if (first === undefined) return undefined
  if (seeds.every((s) => typeof s.value === 'number'))
    return numbersFrom(
      seeds.map((s) => Number(s.value)),
      seeds.every((s) => s.kind === 'date'),
      date1904,
      alone,
    )
  const texts = seeds.flatMap((s) => (typeof s.value === 'string' ? [s.value] : []))
  return texts.length === seeds.length ? wordsFrom(texts, alone) : undefined
}
function numbersFrom(values: readonly number[], dates: boolean, date1904: boolean, alone: 1 | -1): Next {
  const [first = 0, second] = values,
    months = dates && values.length > 1 ? monthsBetween(values, date1904) : undefined
  if (months !== undefined)
    return (step) => {
      const at = dayOf(first, date1904)
      return at === undefined
        ? null
        : inMonth(at.year, at.month + months.by * (values.length - 1 + step), months.day, date1904)
    }
  if (second === undefined) return (step) => first + step * alone
  const count = values.length,
    middle = (count - 1) / 2,
    mean = values.reduce((a, b) => a + b, 0) / count
  const slope =
    values.reduce((sum, v, i) => sum + (i - middle) * (v - mean), 0) /
    values.reduce((sum, _, i) => sum + (i - middle) * (i - middle), 0)
  return (step) => clean(mean + slope * (count - 1 + step - middle))
}
function inMonth(year: number, month: number, day: number, date1904: boolean): number | null {
  const months = year * 12 + month - 1,
    y = Math.floor(months / 12),
    m = round(months, 12) + 1
  return serialFor(y, m, Math.min(day, daysInMonth(y, m)), date1904) ?? null
}
function monthsBetween(
  values: readonly number[],
  date1904: boolean,
): { readonly by: number; readonly day: number } | undefined {
  const days = values.map((v) => (Number.isInteger(v) ? dayOf(v, date1904) : undefined)),
    [a, b] = days
  if (a === undefined || b === undefined || days.some((d) => d === undefined)) return undefined
  const ends = days.every((d) => d !== undefined && d.day === daysInMonth(d.year, d.month)),
    by = (b.year - a.year) * 12 + b.month - a.month,
    day = ends ? 31 : a.day
  const steady = days.every((d, i) => {
    if (d === undefined) return false
    const months = a.year * 12 + a.month + by * i
    return d.year * 12 + d.month === months && (ends || d.day === Math.min(a.day, daysInMonth(d.year, d.month)))
  })
  return by !== 0 && steady ? { by, day } : undefined
}
function wordsFrom(values: readonly string[], alone: 1 | -1): Next | undefined {
  const [first = ''] = values
  for (const list of lists) {
    const places = values.map((v) => list.findIndex((w) => w.toLowerCase() === v.trim().toLowerCase())),
      [from = 0, second] = places,
      by = second === undefined ? alone : second - from
    if (places.every((p, i) => p >= 0 && p === round(from + by * i, list.length))) {
      const upper = first === first.toUpperCase()
      return (step) => {
        const word = list[round(from + by * (values.length - 1 + step), list.length)] ?? ''
        return upper ? word.toUpperCase() : word
      }
    }
  }
  const ends = values.map((v) => /^(.*?)(\d{1,15})(\D*)$/s.exec(v)),
    [one, two] = ends,
    number = Number(one?.[2] ?? 0),
    by = two === undefined || two === null ? alone : Number(two[2]) - number
  if (
    one === undefined ||
    one === null ||
    !ends.every((e, i) => e?.[1] === one[1] && e?.[3] === one[3] && Number(e?.[2]) === number + by * i)
  )
    return undefined
  const [, before = '', digits = '', after = ''] = one,
    quarter = /(^|[^A-Za-z])(q|qtr|quarter) ?$/i.test(before) && number >= 1 && number <= 4
  return (step) => {
    const n = number + by * (values.length - 1 + step),
      now = quarter ? round(n - 1, 4) + 1 : Math.abs(n)
    return `${before}${String(now).padStart(digits.startsWith('0') ? digits.length : 1, '0')}${after}`
  }
}
