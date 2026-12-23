import { calendarOf } from '@office/draw'
import { errorCodes, type Scalar } from '../model/cell.ts'

export interface DecimalMark {
  readonly mark: '.' | ',' | undefined
  readonly grouping: boolean
}
export interface CsvValue {
  readonly value: Scalar
  readonly format: string | undefined
}
const mostDigits = 15
const plain = (value: Scalar): CsvValue => ({ value, format: undefined })
const whole = /^-?(?:0|[1-9]\d*)$/,
  power = /^-?\d(?:[.,]\d+)?[eE][+-]\d{1,3}$/
const patterns = {
  '.': {
    decimal: /^-?(?:0|[1-9]\d*)\.\d+$/,
    grouped: /^-?[1-9]\d{0,2}(?:,\d{3})+(?:\.\d+)?$/,
    sure: /^-?(?:\d+\.(?:\d{1,2}|\d{4,})|0\.\d+|[1-9]\d{0,2}(?:,\d{3})+\.\d+|[1-9]\d{0,2}(?:,\d{3}){2,})$/,
  },
  ',': {
    decimal: /^-?(?:0|[1-9]\d*),\d+$/,
    grouped: /^-?[1-9]\d{0,2}(?:\.\d{3})+(?:,\d+)?$/,
    sure: /^-?(?:\d+,(?:\d{1,2}|\d{4,})|0,\d+|[1-9]\d{0,2}(?:\.\d{3})+,\d+|[1-9]\d{0,2}(?:\.\d{3}){2,})$/,
  },
} as const
const digitsIn = (text: string): number =>
  text
    .replace(/[eE].*$/, '')
    .replace(/\D/g, '')
    .replace(/^0+/, '').length

export function decimalMark(rows: readonly (readonly string[])[], separator: string): DecimalMark {
  let point = false,
    comma = false
  for (const row of rows)
    for (const given of row) {
      const text = given.trim().replace(/%$/, '')
      point ||= patterns['.'].sure.test(text)
      comma ||= patterns[','].sure.test(text)
    }
  if (separator === ',' || !comma) return { mark: separator === ',' || point ? '.' : undefined, grouping: point }
  return { mark: point ? undefined : ',', grouping: true }
}
const least = 2.2250738585072014e-308
const holds = (value: number, text: string): boolean =>
  Number.isFinite(value) && (Math.abs(value) >= least || digitsIn(text) === 0)
const sameDigits = (value: number, text: string): boolean => {
  const digits = (said: string): string =>
    said
      .replace(/[eE].*$/, '')
      .replace(/\D/g, '')
      .replace(/^0+|0+$/g, '')
  return digits(String(value)) === digits(text)
}
function numberIn(text: string, mark: DecimalMark): number | undefined {
  const value = valueWritten(text, mark)
  return value === undefined || !holds(value, text) || (digitsIn(text) > mostDigits && !sameDigits(value, text))
    ? undefined
    : value
}
function valueWritten(text: string, { mark, grouping }: DecimalMark): number | undefined {
  if (whole.test(text)) return digitsIn(text) > mostDigits ? undefined : Number(text)
  if (mark === undefined) return undefined
  if (power.test(text)) return Number(text.replace(mark, '.'))
  const { decimal, grouped } = patterns[mark]
  return decimal.test(text) || (grouping && grouped.test(text))
    ? Number(mark === ',' ? text.replaceAll('.', '').replace(',', '.') : text.replaceAll(',', ''))
    : undefined
}
const clock = /^(\d{2,4}):([0-5]\d)(?::([0-5]\d))?$/
function timeIn(text: string): CsvValue | undefined {
  const m = clock.exec(text)
  if (m === null) return undefined
  const hours = Number(m[1]),
    brief = m[3] === undefined
  return {
    value: (hours * 3600 + Number(m[2]) * 60 + Number(m[3] ?? 0)) / daily,
    format: hours < 24 ? (brief ? 'hh:mm' : 'hh:mm:ss') : brief ? '[h]:mm' : '[h]:mm:ss',
  }
}
const moment = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}))?)?$/,
  startOfDays = 25_569,
  march1900 = 61,
  daily = 86_400
export function dateIn(text: string): { readonly value: number; readonly format: string } | undefined {
  const m = moment.exec(text)
  if (m === null) return undefined
  const [year = 0, month = 0, day = 0, hours = 0, minutes = 0, seconds = 0] = m
      .slice(1)
      .map((part: string | undefined) => Number(part ?? 0)),
    since = Date.UTC(year, month - 1, day) / (daily * 1000) + startOfDays,
    serial = since < march1900 ? since - 1 : since,
    real = serial < 1 ? undefined : calendarOf(serial, false)
  if (real?.year !== year || real.month !== month || real.day !== day || hours > 23 || minutes > 59 || seconds > 59)
    return undefined
  return m[4] === undefined
    ? { value: serial, format: 'yyyy-mm-dd' }
    : {
        value: serial + (hours * 3600 + minutes * 60 + seconds) / daily,
        format: m[6] === undefined ? 'yyyy-mm-dd hh:mm' : 'yyyy-mm-dd hh:mm:ss',
      }
}
const ours: Readonly<DecimalMark> = { mark: '.', grouping: true },
  active = /^[=+\-@\t\r\n＝＋－＠]/
export const readsAsValue = (text: string, mark = ours): boolean => valueOf(text.trim(), mark) !== undefined
const isGuarded = (text: string, mark = ours): boolean => {
  const inside = text.replace(/^'+/, '')
  return inside !== text && (active.test(inside) || readsAsValue(inside, mark))
}
export const guardedText = (text: string, mark = ours): string =>
  active.test(text) || isGuarded(text, mark) ? `'${text}` : text
export function valueIn(text: string, quoted: boolean, mark: DecimalMark, guard = ours): CsvValue {
  if (text === '') return plain(quoted ? '' : null)
  return valueOf(text.trim(), mark) ?? plain(isGuarded(text, guard) ? text.slice(1) : text)
}
function valueOf(bare: string, mark: DecimalMark): CsvValue | undefined {
  const number = numberIn(bare, mark),
    part = bare.endsWith('%') ? numberIn(bare.slice(0, -1), mark) : undefined
  if (number !== undefined) return plain(number)
  if (part !== undefined) {
    const value = Number((part / 100).toPrecision(mostDigits))
    return holds(value, bare) ? { value, format: Number.isInteger(part) ? '0%' : '0.00%' } : undefined
  }
  if (/^true$/i.test(bare)) return plain(true)
  if (/^false$/i.test(bare)) return plain(false)
  const code = errorCodes.find((c) => c === bare)
  if (code !== undefined) return plain({ error: code })
  return dateIn(bare) ?? timeIn(bare)
}
