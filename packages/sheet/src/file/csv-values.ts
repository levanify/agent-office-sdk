import { calendarOf } from '@office/draw'
import { errorCodes, type Scalar } from '../model/cell.ts'

export interface DecimalMark { readonly mark: '.' | ',' | undefined; readonly grouping: boolean }
export interface CsvValue { readonly value: Scalar; readonly format: string | undefined }
const mostDigits = 15
const plain = (value: Scalar): CsvValue => ({ value, format: undefined })
const whole = /^-?(?:0|[1-9]\d*)$/, power = /^-?\d(?:[.,]\d+)?[eE][+-]\d{1,3}$/
const patterns = {
  '.': { decimal: /^-?(?:0|[1-9]\d*)\.\d+$/, grouped: /^-?[1-9]\d{0,2}(?:,\d{3})+(?:\.\d+)?$/, sure: /^-?(?:\d+\.(?:\d{1,2}|\d{4,})|0\.\d+|[1-9]\d{0,2}(?:,\d{3})+\.\d+|[1-9]\d{0,2}(?:,\d{3}){2,})$/ },
  ',': { decimal: /^-?(?:0|[1-9]\d*),\d+$/, grouped: /^-?[1-9]\d{0,2}(?:\.\d{3})+(?:,\d+)?$/, sure: /^-?(?:\d+,(?:\d{1,2}|\d{4,})|0,\d+|[1-9]\d{0,2}(?:\.\d{3})+,\d+|[1-9]\d{0,2}(?:\.\d{3}){2,})$/ },
} as const
const digitsIn = (text: string): number => text.replace(/[eE].*$/, '').replace(/\D/g, '').replace(/^0+/, '').length

export function decimalMark(rows: readonly (readonly string[])[], separator: string): DecimalMark {
  let point = false, comma = false
  for (const row of rows) for (const given of row) {
    const text = given.trim().replace(/%$/, '')
    point ||= patterns['.'].sure.test(text)
    comma ||= patterns[','].sure.test(text)
  }
  if (separator === ',' || !comma) return { mark: separator === ',' || point ? '.' : undefined, grouping: point }
  return { mark: point ? undefined : ',', grouping: true }
}
const least = 2.2250738585072014e-308
function numberIn(text: string, mark: DecimalMark): number | undefined {
  const value = valueWritten(text, mark)
  return value === undefined || !Number.isFinite(value) || Math.abs(value) < least && digitsIn(text) > 0 ? undefined : value
}
function valueWritten(text: string, { mark, grouping }: DecimalMark): number | undefined {
  if (digitsIn(text) > mostDigits) return undefined
  if (whole.test(text)) return Number(text)
  if (mark === undefined) return undefined
  if (power.test(text)) return Number(text.replace(mark, '.'))
  const { decimal, grouped } = patterns[mark]
  return decimal.test(text) || (grouping && grouped.test(text)) ? Number(mark === ',' ? text.replaceAll('.', '').replace(',', '.') : text.replaceAll(',', '')) : undefined
}
const moment = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}))?)?$/, startOfDays = 25_569, march1900 = 61, daily = 86_400
function dateIn(text: string): CsvValue | undefined {
  const m = moment.exec(text)
  if (m === null) return undefined
  const [year = 0, month = 0, day = 0, hours = 0, minutes = 0, seconds = 0] = m.slice(1).map((part: string | undefined) => Number(part ?? 0)), since = Date.UTC(year, month - 1, day) / (daily * 1000) + startOfDays, serial = since < march1900 ? since - 1 : since, real = serial < 1 ? undefined : calendarOf(serial, false)
  if (real?.year !== year || real.month !== month || real.day !== day || hours > 23 || minutes > 59 || seconds > 59) return undefined
  return m[4] === undefined ? { value: serial, format: 'yyyy-mm-dd' } : { value: serial + (hours * 3600 + minutes * 60 + seconds) / daily, format: m[6] === undefined ? 'yyyy-mm-dd hh:mm' : 'yyyy-mm-dd hh:mm:ss' }
}
const guarded = /^''?[=+\-@\t\r\n＝＋－＠]/
export function valueIn(text: string, quoted: boolean, mark: DecimalMark): CsvValue {
  if (text === '') return plain(quoted ? '' : null)
  const bare = text.trim(), number = numberIn(bare, mark), part = bare.endsWith('%') ? numberIn(bare.slice(0, -1), mark) : undefined
  if (number !== undefined) return plain(number)
  if (part !== undefined) return { value: Number((part / 100).toPrecision(mostDigits)), format: Number.isInteger(part) ? '0%' : '0.00%' }
  if (/^true$/i.test(bare)) return plain(true)
  if (/^false$/i.test(bare)) return plain(false)
  const code = errorCodes.find((c) => c === bare)
  if (code !== undefined) return plain({ error: code })
  return dateIn(bare) ?? plain(guarded.test(text) ? text.slice(1) : text)
}
export const guardedText = (text: string): string => (/^[=+\-@\t\r\n＝＋－＠]|^'[=+\-@\t\r\n＝＋－＠]/.test(text) ? `'${text}` : text)
