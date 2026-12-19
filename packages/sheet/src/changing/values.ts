import { refuse, type Refusal } from '@office/core'
import type { Scalar } from '../model/cell.ts'
import { typedNumber } from '../model/digits.ts'
import { serialFor } from '../values/dates.ts'
import type { CellValue } from './inputs.ts'

export type Look = 'date' | 'dateTime' | 'time' | 'text'
export type Said = { readonly kind: 'skip' } | { readonly kind: 'clear' } | { readonly kind: 'formula'; readonly text: string } | { readonly kind: 'value'; readonly value: Scalar; readonly look?: Look }
const longest = 32_767
export const lookFormats: Readonly<Record<Exclude<Look, 'text'>, string>> = { date: 'yyyy-mm-dd', dateTime: 'yyyy-mm-dd hh:mm', time: 'hh:mm' }

const asTyped = (value: number): number => (Number.isInteger(value) ? typedNumber(String(value)) : value)
const textSaid = (value: string, look?: Look): Said | Refusal<'invalid'> => (value.length > longest ? refuse('invalid', `A cell holds at most ${longest} characters. This text has ${value.length}`) : { kind: 'value', value, ...(look === undefined ? {} : { look }) })
export function said(value: CellValue, date1904: boolean): Said | Refusal<'invalid'> {
  if (value === null || value === '') return { kind: 'clear' }
  if (typeof value === 'number') return Number.isFinite(value) ? { kind: 'value', value: value === 0 ? 0 : asTyped(value) } : refuse('invalid', 'That is not a number that Excel can hold')
  if (typeof value === 'boolean') return { kind: 'value', value }
  if (typeof value === 'string') return value.startsWith('=') && value.length > 1 ? { kind: 'formula', text: value } : textSaid(value)
  switch (value.kind) {
    case 'skip': return value
    case 'text': return value.text === '' ? { kind: 'clear' } : textSaid(value.text, /^[=+@'-]/.test(value.text) ? 'text' : undefined)
    case 'time': { const time = timeOf(value.time); return time === undefined ? refuse('invalid', `"${value.time}" is not a time. Write it like 14:30 or 14:30:15`) : { kind: 'value', value: time, look: 'time' } }
    case 'date': { const day = dayOf(value.date, date1904); return day === undefined ? wrongDay(value.date, date1904) : { kind: 'value', value: day, look: 'date' } }
    case 'dateTime': {
      const [date = '', clock = ''] = value.dateTime.split(/[T ]/), day = dayOf(date, date1904), time = timeOf(clock)
      return day === undefined ? wrongDay(date, date1904) : time === undefined ? refuse('invalid', `"${value.dateTime}" is not a date with a time. Write it like 2026-12-31T14:30`) : { kind: 'value', value: day + time, look: 'dateTime' }
    }
  }
}
const wrongDay = (text: string, date1904: boolean): Refusal<'invalid'> => refuse('invalid', `"${text}" is not a day that Excel knows. Write it like 2026-12-31, from ${date1904 ? '1904-01-01' : '1900-01-01'} to 9999-12-31`)
function dayOf(text: string, date1904: boolean): number | undefined {
  const parts = /^(\d{4})-(\d{2})-(\d{2})$/.exec(text)
  if (parts === null) return undefined
  const [year, month, day] = [Number(parts[1]), Number(parts[2]), Number(parts[3])], there = new Date(Date.UTC(year, month - 1, day))
  if (there.getUTCMonth() !== month - 1 || there.getUTCDate() !== day || year < 1900) return undefined
  const serial = serialFor(year, month, day, date1904)
  return serial === undefined || serial < (date1904 ? 0 : 1) ? undefined : serial
}
function timeOf(text: string): number | undefined {
  const parts = /^(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d{1,3})?))?$/.exec(text)
  if (parts === null) return undefined
  const [hours, minutes, seconds] = [Number(parts[1]), Number(parts[2]), Number(parts[3] ?? 0)]
  return hours > 23 || minutes > 59 || seconds >= 60 ? undefined : (hours * 3600 + minutes * 60 + seconds) / 86_400
}
