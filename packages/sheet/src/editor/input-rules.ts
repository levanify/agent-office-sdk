import { NumberFormats, isDateFormat, readFormat } from '@office/draw'
import { loadFormula, writeFormula } from '../calculator/formula-text.ts'
import { boxOfReference } from '../calculator/formula-reference.ts'
import { boxIn } from '../model/boxes.ts'
import type { Formula, Scalar, StoredFormula } from '../model/cell.ts'
import { shownValue } from '../model/cell.ts'
import type { InputRule } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { isInside, type Spot } from './states/choosing.ts'
import type { Typed } from '../changing/typed-text.ts'

export interface Judged { readonly kind: 'stop' | 'warning' | 'information'; readonly message: string }
const mostChoices = 1_000
export const ruleAt = (sheet: SheetReader, spot: Spot): InputRule | undefined => sheet.parts.inputRules.find((rule) => rule.areas.some((area) => { const box = boxIn(sheet, area); return box !== undefined && isInside(box, spot) }))

function cellsOf(book: WorkbookReader, sheet: SheetReader, formula: Formula): readonly { readonly value: Scalar; readonly format: string }[] | undefined {
  const [part, ...more] = formula.parts.filter((p) => typeof p !== 'string' || p.trim() !== '')
  if (typeof part === 'string' && more.length === 0) {
    const named = book.names.find((n) => n.name.toLowerCase() === part.trim().toLowerCase() && (n.sheet === undefined || n.sheet === sheet.id))
    return named === undefined ? undefined : cellsOf(book, sheet, loadFormula(named.means))
  }
  if (part === undefined || typeof part === 'string' || more.length > 0) return undefined
  const on = part.sheet === undefined ? sheet : book.sheet(part.sheet), box = on === undefined ? undefined : boxOfReference(on, part), found: { readonly value: Scalar; readonly format: string }[] = []
  if (on === undefined || box === undefined) return undefined
  for (let row = box.fromRow; row <= Math.min(box.toRow, Math.max(box.fromRow, on.used.rows)) && found.length < mostChoices; row++) for (let column = box.fromColumn; column <= box.toColumn && found.length < mostChoices; column++) {
    const r = on.rows.keyAt(row), c = on.columns.keyAt(column), cell = r === undefined || c === undefined ? undefined : on.cell(r, c), value = shownValue(cell)
    if (value !== null && value !== '') found.push({ value, format: book.style(cell?.style ?? 0).numberFormat })
  }
  return found
}
const plainText = (means: StoredFormula): string | undefined => { const { parts } = loadFormula(means), [only] = parts, quoted = parts.length === 1 && typeof only === 'string' ? /^"((?:[^"]|"")*)"$/.exec(only.trim()) : null; return quoted?.[1]?.replaceAll('""', '"') }
export function choicesOf(book: WorkbookReader, sheet: SheetReader, rule: InputRule): readonly string[] | undefined {
  if (rule.kind !== 'list' || rule.first === undefined) return undefined
  const typed = plainText(rule.first)
  if (typed !== undefined) return typed.split(',').map((t) => t.trim()).filter((t) => t !== '')
  const cells = cellsOf(book, sheet, loadFormula(rule.first)), formats = new NumberFormats({ date1904: book.calculation.date1904 })
  return cells?.map(({ value, format }) => (typeof value === 'object' && value !== null ? value.error : formats.show(value, format, undefined).text))
}
function limitOf(book: WorkbookReader, sheet: SheetReader, stored: StoredFormula | undefined): number | undefined {
  if (stored === undefined) return undefined
  const formula = loadFormula(stored), [only] = formula.parts, number = formula.parts.length === 1 && typeof only === 'string' ? Number(only.trim()) : Number.NaN
  if (Number.isFinite(number)) return number
  const value = cellsOf(book, sheet, formula)?.[0]?.value
  return typeof value === 'number' ? value : undefined
}
function within(rule: InputRule, value: number, first: number, second: number | undefined): boolean {
  switch (rule.compare) {
    case 'between': return second === undefined || value >= Math.min(first, second) && value <= Math.max(first, second)
    case 'notBetween': return second === undefined || value < Math.min(first, second) || value > Math.max(first, second)
    case 'equal': return value === first
    case 'notEqual': return value !== first
    case 'lessThan': return value < first
    case 'lessThanOrEqual': return value <= first
    case 'greaterThan': return value > first
    case 'greaterThanOrEqual': return value >= first
  }
}
function fits(book: WorkbookReader, sheet: SheetReader, rule: InputRule, value: Typed['value']): boolean {
  if (value === null || rule.kind === 'none' || rule.kind === 'custom' || typeof value === 'string' && value.startsWith('=')) return true
  const said = typeof value === 'object' ? value.text : value
  if (rule.kind === 'list') { const choices = choicesOf(book, sheet, rule), text = typeof said === 'boolean' ? String(said).toUpperCase() : String(said); return choices === undefined || choices.some((c) => c === text || typeof said === 'number' && Number(c.replace(/[,\s]/g, '')) === said) }
  const measured = rule.kind === 'textLength' ? String(said).length : typeof said === 'number' ? said : undefined, first = limitOf(book, sheet, rule.first)
  if (measured === undefined || rule.kind === 'whole' && !Number.isInteger(measured)) return false
  return first === undefined || within(rule, measured, first, limitOf(book, sheet, rule.second))
}
const kinds = { none: 'a value', whole: 'a whole number', decimal: 'a number', list: 'one of the choices in the list', date: 'a date', time: 'a time', textLength: 'a text of the right length', custom: 'a value that fits the rule' } as const
const compares = { between: 'between', notBetween: 'not between', equal: 'equal to', notEqual: 'not equal to', lessThan: 'less than', lessThanOrEqual: 'at most', greaterThan: 'greater than', greaterThanOrEqual: 'at least' } as const
export function saysLimit(book: WorkbookReader, sheet: SheetReader, rule: InputRule, spot: Spot): string {
  const shown = (stored: StoredFormula | undefined): string => {
    if (stored === undefined) return ''
    const text = writeFormula(loadFormula(stored), { book, sheet, ...spot }).replace(/^=/, ''), number = Number(text)
    return Number.isFinite(number) && (rule.kind === 'date' || rule.kind === 'time') ? new NumberFormats({ date1904: book.calculation.date1904 }).show(number, rule.kind === 'date' ? 'd mmm yyyy' : 'h:mm', undefined).text : text
  }
  if (rule.kind === 'list' || rule.kind === 'none') return `${kinds[rule.kind]}`
  if (rule.kind === 'custom') return `a value for which ${shown(rule.first)} is true`
  return `${kinds[rule.kind]} ${compares[rule.compare]} ${shown(rule.first)}${rule.compare === 'between' || rule.compare === 'notBetween' ? ` and ${shown(rule.second)}` : ''}`
}
export const saysRule = (book: WorkbookReader, sheet: SheetReader, rule: InputRule, spot: Spot): string => `This cell takes ${saysLimit(book, sheet, rule, spot)}`
export function judgeTyped(book: WorkbookReader, sheet: SheetReader, spot: Spot, value: Typed['value']): Judged | undefined {
  const rule = ruleAt(sheet, spot)
  if (rule === undefined || rule.silent === true || fits(book, sheet, rule, value)) return undefined
  return { kind: rule.strict === 'warning' ? 'warning' : rule.strict === 'information' ? 'information' : 'stop', message: rule.errorText ?? saysRule(book, sheet, rule, spot) }
}
export const isDateStyle = (format: string): boolean => isDateFormat(readFormat(format))
