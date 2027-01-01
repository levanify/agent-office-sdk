import { Schema } from 'effect'
import { taking, isRefusal, refuse, type Refusal } from '@office/core'
import { whyExcelCannotLoad } from '../calculator/excel-loads.ts'
import { notCalculated } from '../calculator/error-flow.ts'
import { loadFormula, readFormula, storeFormula } from '../calculator/formula-text.ts'
import type { StoredFormula } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { generalText } from '../values/reading.ts'
import type { Located } from './where.ts'
import { formulaFrom } from './where.ts'
import { said } from './values.ts'

export const Limit = Schema.Union([
  Schema.Finite,
  Schema.String,
  taking({ kind: Schema.Literal('date'), date: Schema.String }),
  taking({ kind: Schema.Literal('dateTime'), dateTime: Schema.String }),
  taking({ kind: Schema.Literal('time'), time: Schema.String }),
]).annotate({
  description:
    'A number, a text, a date such as {"kind":"date","date":"2026-12-31"}, or a formula that starts with =, written as for the first cell of the range',
})
export type Limit = typeof Limit.Type
export const comparisons = [
  'between',
  'notBetween',
  'equal',
  'notEqual',
  'greaterThan',
  'lessThan',
  'greaterThanOrEqual',
  'lessThanOrEqual',
] as const
type Wrong = Refusal<'invalid' | 'deleted'>

const quoted = (text: string): string => `"${text.replaceAll('"', '""')}"`
export function plainFormula(book: WorkbookReader, sheet: SheetReader, text: string): StoredFormula | Wrong {
  const read = readFormula(text, { book, sheet })
  return isRefusal(read) ? read : storeFormula({ ...read, kind: 'plain' })
}
export function ruleFormula(book: WorkbookReader, { sheet, area }: Located, text: string): StoredFormula | Wrong {
  const read = formulaFrom(book, text, { sheet: sheet.id, row: area.fromRow, column: area.fromColumn }),
    slip = isRefusal(read) ? undefined : whyExcelCannotLoad(read)
  if (slip !== undefined) return refuse('invalid', slip)
  return isRefusal(read) ? read : storeFormula({ ...read, kind: 'plain' })
}
export function limitFormula(book: WorkbookReader, at: Located, limit: Limit): StoredFormula | Wrong {
  if (typeof limit === 'string' && limit.startsWith('=')) return ruleFormula(book, at, limit)
  const value =
    typeof limit === 'string' ? { kind: 'value' as const, value: limit } : said(limit, book.calculation.date1904)
  if (isRefusal(value)) return value
  if (value.kind !== 'value' || (typeof value.value !== 'number' && typeof value.value !== 'string'))
    return refuse('invalid', 'A limit has to be a number, a text, a date or a formula')
  return plainFormula(book, at.sheet, typeof value.value === 'number' ? generalText(value.value) : quoted(value.value))
}
export function limitsFor(
  book: WorkbookReader,
  at: Located,
  how: (typeof comparisons)[number],
  value: Limit,
  and: Limit | undefined,
): readonly StoredFormula[] | Wrong {
  const two = how === 'between' || how === 'notBetween'
  if (two !== (and !== undefined))
    return refuse(
      'invalid',
      two ? `${how} needs a second limit in "and"` : `${how} takes one limit, so leave out "and"`,
    )
  const first = limitFormula(book, at, value),
    second = and === undefined ? undefined : limitFormula(book, at, and)
  return isRefusal(first) ? first : isRefusal(second) ? second : second === undefined ? [first] : [first, second]
}
export function whyNotWorkedOut(
  book: WorkbookReader,
  home: SheetId,
  formulas: readonly (StoredFormula | undefined)[],
): Refusal<'unsupported'> | undefined {
  for (const stored of formulas) {
    const { unsupported, unknownNames } =
        stored === undefined ? { unsupported: [], unknownNames: [] } : notCalculated(loadFormula(stored), book, home),
      [name] = [...unsupported, ...unknownNames]
    if (name !== undefined)
      return refuse(
        'unsupported',
        `The rule uses ${name}, which we cannot calculate. Use another function, or make this rule in Excel`,
      )
  }
  return undefined
}
