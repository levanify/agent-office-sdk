import { formatNumber, isDateFormat, readFormat } from '@office/draw'
import type { Scalar } from '../model/cell.ts'
import { typedNumber } from '../model/digits.ts'

export interface Reading { readonly format: string; readonly date1904: boolean; readonly dayFirst: boolean; readonly year: number }
export interface Typed { readonly value: number | string | boolean | null | { readonly kind: 'text'; readonly text: string }; readonly format?: string }

const longestMoment = 200, months = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'] as const
const monthNamed = (text: string): number => months.findIndex((m) => text.toLowerCase().startsWith(m)) + 1
const longMonth = '(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)'
const fullYear = (text: string | undefined, year: number): number => (text === undefined ? year : text.length > 2 ? Number(text) : Number(text) < 30 ? 2000 + Number(text) : 1900 + Number(text))

export function serialOf(year: number, month: number, day: number, date1904: boolean): number | undefined {
  const at = Date.UTC(year, month - 1, day), date = new Date(at)
  if (date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day || year < 1900 || year > 9999) return undefined
  const days = Math.round(at / 86_400_000) + 25_569, serial = date1904 ? days - 1462 : days < 61 ? days - 1 : days
  return serial < 0 ? undefined : serial
}
interface Moment { readonly serial: number; readonly format: string }
function readTime(text: string): Moment | undefined {
  const m = /^(\d{1,4})(?::(\d{1,2}))?(?::(\d{1,2}(?:\.\d+)?))?\s*([ap])?m?$/i.exec(text)
  if (m === null || m[2] === undefined && m[4] === undefined) return undefined
  const hour = Number(m[1]), minute = Number(m[2] ?? 0), second = Number(m[3] ?? 0), half = m[4]?.toLowerCase()
  if (minute > 59 || second >= 60 || half !== undefined && (hour < 1 || hour > 12)) return undefined
  const real = half === undefined ? hour : (hour % 12) + (half === 'p' ? 12 : 0), seconds = m[3] === undefined ? '' : ':ss'
  return { serial: (real * 3600 + minute * 60 + second) / 86_400, format: half !== undefined ? `h:mm${seconds} AM/PM` : hour > 23 ? `[h]:mm${seconds === '' ? ':ss' : seconds}` : `h:mm${seconds}` }
}
function readDay(text: string, { date1904, dayFirst, year }: Reading): Moment | undefined {
  const make = (y: number, m: number, d: number, format: string): Moment | undefined => { const serial = serialOf(y, m, d, date1904); return serial === undefined ? undefined : { serial, format } }
  const iso = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(text)
  if (iso !== null) return make(Number(iso[1]), Number(iso[2]), Number(iso[3]), 'yyyy-mm-dd')
  const plain = /^(\d{1,2})[-/](\d{1,2})(?:[-/](\d{2}|\d{4}))?$/.exec(text)
  if (plain !== null) {
    const a = Number(plain[1]), b = Number(plain[2]), firstIsDay = dayFirst ? b <= 12 : a > 12, y = fullYear(plain[3], year)
    return make(y, firstIsDay ? b : a, firstIsDay ? a : b, plain[3] === undefined ? 'd-mmm' : dayFirst ? 'd/m/yyyy' : 'm/d/yyyy')
  }
  const named = new RegExp(`^(\\d{1,2})[-/ ]${longMonth}(?:[-/, ]+(\\d{2}|\\d{4}))?$`, 'i').exec(text)
  if (named !== null) return make(fullYear(named[3], year), monthNamed(named[2] ?? ''), Number(named[1]), named[3] === undefined ? 'd-mmm' : 'd-mmm-yy')
  const monthFirst = new RegExp(`^${longMonth}[-/ ](\\d{1,2})(?:,? +(\\d{4}))?$`, 'i').exec(text)
  if (monthFirst !== null && Number(monthFirst[2]) <= 31) return make(fullYear(monthFirst[3], year), monthNamed(monthFirst[1] ?? ''), Number(monthFirst[2]), monthFirst[3] === undefined ? 'd-mmm' : 'd-mmm-yy')
  const month = new RegExp(`^${longMonth}[-/ ](\\d{2}|\\d{4})$`, 'i').exec(text)
  return month === null ? undefined : make(fullYear(month[2], year), monthNamed(month[1] ?? ''), 1, 'mmm-yy')
}
function readMoment(text: string, reading: Reading): Moment | undefined {
  if (text.length > longestMoment) return undefined
  const time = readTime(text), day = time === undefined ? readDay(text, reading) : undefined
  if (time !== undefined || day !== undefined) return time ?? day
  const both = /^(.*[^ T])[ T]+(\d{1,2}:\d{2}.*)$/.exec(text), date = both === null ? undefined : readDay(both[1] ?? '', reading), clock = both === null ? undefined : readTime(both[2] ?? '')
  return date === undefined || clock === undefined ? undefined : { serial: date.serial + clock.serial, format: `${date.format === 'd-mmm' || date.format === 'mmm-yy' ? 'd/m/yyyy' : date.format} h:mm` }
}
function readNumber(text: string): Typed | undefined {
  const round = /^\((.+)\)$/.exec(text), inner = (round?.[1] ?? text).trim()
  const m = /^(?:([+-])\s*)?(?:([$€£¥₩₹]|S\$|US\$|HK\$)\s*)?([+-])?((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)(e[+-]?\d+)?\s*(%|[$€£¥₩₹])?$/i.exec(inner)
  if (m === null || round !== null && (m[1] ?? m[3]) !== undefined || m[2] !== undefined && m[6] !== undefined) return undefined
  const digits = m[4] ?? '', grouped = digits.includes(','), percent = m[6] === '%', money = m[2] ?? (percent ? undefined : m[6])
  const size = typedNumber(digits.replaceAll(',', '') + (m[5] ?? '')), value = (round !== null) !== ((m[1] ?? m[3]) === '-') ? -size : size
  if (!Number.isFinite(value)) return undefined
  const decimals = /\.\d/.test(digits) ? '.00' : ''
  if (percent) return { value: Number((value / 100).toPrecision(15)), format: `0${decimals}%` }
  if (money !== undefined) return { value, format: m[2] === undefined ? `#,##0${decimals} "${money}"` : `${money.length > 1 ? `"${money}"` : money}#,##0${decimals}` }
  if (grouped) return { value, format: `#,##0${decimals}` }
  return m[5] === undefined ? { value } : { value, format: '0.00E+00' }
}
function readFraction(text: string): Typed | undefined {
  const m = /^(-)?(\d+) (\d{1,3})\/(\d{1,3})$/.exec(text), below = Number(m?.[4])
  if (m === null || below === 0) return undefined
  const value = Number(m[2]) + Number(m[3]) / below, places = '?'.repeat(Math.min(2, (m[4] ?? '').length))
  return { value: m[1] === undefined ? value : -value, format: `# ${places}/${places}` }
}
export function readTyped(typed: string, reading: Reading): Typed {
  const text = typed.trim()
  if (typed === '') return { value: null }
  if (typed.startsWith("'")) return { value: { kind: 'text', text: typed.slice(1) } }
  if (reading.format === '@') return { value: { kind: 'text', text: typed } }
  if (text.startsWith('=') && text !== '=') return { value: text }
  if (/^@[A-Za-z]/.test(text)) return { value: `=${text.slice(1)}` }
  const number = readNumber(text) ?? readFraction(text)
  if (number !== undefined) return settled(number, reading)
  if (/^(true|false)$/i.test(text)) return { value: text.toLowerCase() === 'true' }
  const moment = readMoment(text, reading)
  if (moment !== undefined) return settled({ value: moment.serial, format: moment.format }, reading)
  if (/^[+-]\s*[A-Za-z$(\d.]/.test(text) && !/^[+-][\d.,]*$/.test(text)) return { value: `=${text}` }
  return { value: typed.startsWith('=') ? { kind: 'text', text: typed } : typed }
}
export const showsPercent = (format: string): boolean => /%/.test(format.replace(/"[^"]*"|\\./g, ''))
export function readKeyed(keyed: string, reading: Reading): Typed {
  const read = readTyped(keyed, reading)
  return typeof read.value === 'number' && Math.abs(read.value) >= 1 && showsPercent(reading.format) && /^[-+]?\(?[-+]?[\d.,]+\)?$/.test(keyed.trim()) ? { value: Number((read.value / 100).toPrecision(15)) } : read
}
const settled = ({ value, format }: Typed, reading: Reading): Typed => (format === undefined || reading.format !== 'General' ? { value } : { value, format })

const plainNumber = (value: number): string => String(Number(value.toPrecision(15))).replace('e', 'E')
export function textForTyping(value: Scalar, quoted: boolean, reading: Reading): string {
  if (value === null) return ''
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  if (typeof value === 'object') return value.error
  if (typeof value === 'string') return quoted || typeof readTyped(value, { ...reading, format: 'General' }).value !== 'string' || /^[='@+]/.test(value) ? `'${value}` : value
  const code = readFormat(reading.format)
  if (isDateFormat(code) && value >= 0) {
    const day = reading.dayFirst ? 'd/m/yyyy' : 'm/d/yyyy', whole = Math.floor(value), time = value - whole > 1e-9 ? ' h:mm:ss' : ''
    const shown = formatNumber(value, whole === 0 && time !== '' ? 'h:mm:ss' : day + time, { date1904: reading.date1904 })
    if (!shown.impossible) return shown.text
  }
  return showsPercent(reading.format) ? `${plainNumber(Number((value * 100).toPrecision(15)))}%` : plainNumber(value)
}
