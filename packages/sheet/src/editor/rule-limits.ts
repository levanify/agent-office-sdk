import { isDateFormat, NumberFormats, readFormat } from '@office/draw'
import { loadFormula, writeFormula } from '../calculator/formula-text.ts'
import type { StoredFormula } from '../model/cell.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { Spot } from './states/choosing.ts'
import { readTyped, textForTyping, type Reading } from '../changing/typed-text.ts'

export interface RuleGround { readonly book: WorkbookReader; readonly sheet: SheetReader; readonly spot: Spot; readonly reading: Reading }
export type Said<T> = { readonly ok: T } | { readonly wrong: string }

const wordsOf = ({ book, sheet, spot }: RuleGround, stored: StoredFormula): string => writeFormula(loadFormula(stored), { book, sheet, ...spot }).replace(/^=/, '')
export function shownFormula(ground: RuleGround, stored: StoredFormula | undefined): string { return stored === undefined ? '' : `=${wordsOf(ground, stored)}` }
export function shownLimit(ground: RuleGround, stored: StoredFormula | undefined, format = 'General'): string {
  if (stored === undefined) return ''
  const text = wordsOf(ground, stored), quoted = /^"((?:[^"]|"")*)"$/.exec(text)?.[1], number = Number(text)
  if (quoted !== undefined) return quoted.replaceAll('""', '"')
  if (text.trim() === '' || !Number.isFinite(number)) return `=${text}`
  return format === 'General' ? text : isDateFormat(readFormat(format)) ? textForTyping(number, false, { ...ground.reading, format }) : new NumberFormats({ date1904: ground.reading.date1904 }).show(number, format, undefined).text
}
export function limitSaid(text: string, reading: Reading, numberOnly: boolean): Said<number | string> {
  if (text.trim() === '') return { wrong: 'Write a limit' }
  const { value } = readTyped(text.trim(), { ...reading, format: 'General' })
  if (typeof value === 'number') return { ok: value }
  const said = typeof value === 'object' ? value?.text ?? '' : String(value)
  return numberOnly && !said.startsWith('=') ? { wrong: `"${text.trim()}" is not a number or a date. A formula begins with =` } : { ok: said }
}
export const formulaSaid = (text: string): Said<string> => (text.replace(/^=/, '').trim() === '' ? { wrong: 'Write a formula, such as =B2>10' } : { ok: text.trim().startsWith('=') ? text.trim() : `=${text.trim()}` })
