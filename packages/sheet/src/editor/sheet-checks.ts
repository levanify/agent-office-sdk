import type { Slow } from '@office/draw/editor'
import { spillBlocker } from '../calculator/spill-blocker.ts'
import { calculatorOf } from '../calculator/calculate.ts'
import { writeBox } from '../model/address.ts'
import type { Cell, Formula } from '../model/cell.ts'
import { isError, shownValue } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { boxOfReference } from '../calculator/formula-reference.ts'
import type { Spot } from './states/choosing.ts'

export const findingKinds = ['error', 'old', 'differs', 'typedNumber'] as const
export type FindingKind = (typeof findingKinds)[number]
export interface Finding {
  readonly kind: FindingKind
  readonly sheet: SheetId
  readonly at: Spot
  readonly says: string
  readonly mayHold?: true
}

export function relativeFormula(book: WorkbookReader, sheet: SheetReader, formula: Formula, at: Spot): string {
  return formula.parts
    .map((part) => {
      if (typeof part === 'string') return part
      const on = part.sheet === undefined ? sheet : book.sheet(part.sheet),
        box = on === undefined ? undefined : boxOfReference(on, part),
        { fixed } = part
      if (box === undefined) return '#REF!'
      const row = (line: number, still: boolean): string => (still ? `R${line}` : `R[${line - at.row}]`),
        column = (line: number, still: boolean): string => (still ? `C${line}` : `C[${line - at.column}]`)
      return `${part.sheet ?? ''}${part.shape === 'columns' ? '' : row(box.fromRow, fixed.fromRow)}${part.shape === 'rows' ? '' : column(box.fromColumn, fixed.fromColumn)}${part.shape === 'cell' ? '' : `:${part.shape === 'columns' ? '' : row(box.toRow, fixed.toRow)}${part.shape === 'rows' ? '' : column(box.toColumn, fixed.toColumn)}`}`
    })
    .join('')
}
export function typedNumbersIn(formula: Formula): readonly string[] {
  const text = formula.parts
      .map((part) => (typeof part === 'string' ? part : '§'))
      .join('')
      .replace(/"(?:[^"]|"")*"/g, '""'),
    found: string[] = []
  for (const m of text.matchAll(/(^|[-+*/^&(,\s])(\d+(?:\.\d+)?%?)(?=\s*(.|$))/g)) {
    const [all, before = '', number = '', after = ''] = m,
      left =
        text
          .slice(0, m.index + all.length - number.length)
          .trimEnd()
          .at(-1) ?? ''
    if (['0', '1', '100%'].includes(number) || (before === '' && after === '')) continue
    if ((/[-+*/^]/.test(left) && !/^[-+]$/.test(text.slice(0, m.index + 1).trim())) || /[-+*/^]/.test(after))
      found.push(number)
  }
  return found
}
const notCurrent = {
  missing: 'There is no result',
  out_of_date: 'The result is out of date',
  may_be_old: 'The result may be old',
} as const
function asOld({ result }: Cell, isApart: boolean): Pick<Finding, 'says' | 'mayHold'> | undefined {
  if (result?.state !== 'missing' && result?.state !== 'out_of_date' && result?.state !== 'may_be_old') return undefined
  return result.state === 'missing'
    ? { says: notCurrent.missing }
    : isApart
      ? { says: notCurrent[result.state], mayHold: true }
      : { says: 'It rests on a number that is not current' }
}

export function* findingsIn(book: WorkbookReader, sheet: SheetReader, most = 2_000): Slow<readonly Finding[]> {
  let steps = 0
  const calculator = calculatorOf(book),
    apart =
      calculator === undefined
        ? undefined
        : new Set(calculator.onlyExcel().flatMap((c) => (c.sheet === sheet.id ? [`${c.row}/${c.column}`] : []))),
    found: Finding[] = [],
    patterns = new Map<string, string>(),
    spots: { readonly at: Spot; readonly pattern: string }[] = []
  for (const [rowKey, cells] of sheet.filledRows) {
    const row = sheet.rows.positionOf(rowKey)
    if (++steps % 50 === 0) yield undefined
    if (row === undefined) continue
    for (const [columnKey, cell] of cells) {
      const column = sheet.columns.positionOf(columnKey)
      if (column === undefined) continue
      const at = { row, column },
        value = shownValue(cell),
        add = (kind: FindingKind, its: Pick<Finding, 'says' | 'mayHold'>): void => {
          if (found.length < most) found.push({ kind, sheet: sheet.id, at, ...its })
        },
        old = asOld(cell, cell.formula !== undefined && apart?.has(`${rowKey}/${columnKey}`) !== false)
      if (isError(value) && typeof value === 'object' && value !== null) {
        const blocked =
          value.error === '#SPILL!' && cell.formula !== undefined ? spillBlocker(book, sheet, at) : undefined
        add('error', { says: blocked === undefined ? value.error : value.error + ' blocked by ' + blocked })
      } else if (old !== undefined) add('old', old)
      if (cell.formula === undefined || cell.spilledFrom !== undefined) continue
      const pattern = relativeFormula(book, sheet, cell.formula, at),
        numbers = typedNumbersIn(cell.formula)
      patterns.set(`${row}:${column}`, pattern)
      spots.push({ at, pattern })
      if (numbers.length > 0)
        add('typedNumber', { says: `${[...new Set(numbers)].slice(0, 3).join(', ')} is typed in the formula` })
    }
  }
  for (const { at, pattern } of spots) {
    if (found.length >= most) break
    const beside = (down: number, right: number): string | undefined =>
        patterns.get(`${at.row + down}:${at.column + right}`),
      left = beside(0, -1),
      right = beside(0, 1),
      above = beside(-1, 0),
      below = beside(1, 0)
    const inRow = left !== undefined && left === right && left !== pattern,
      inColumn = above !== undefined && above === below && above !== pattern
    if (inRow && above !== pattern && below !== pattern)
      found.push({ kind: 'differs', sheet: sheet.id, at, says: 'Differs from the formulas to the left and right' })
    else if (inColumn && left !== pattern && right !== pattern)
      found.push({ kind: 'differs', sheet: sheet.id, at, says: 'Differs from the formulas above and below' })
  }
  return found.sort(
    (a, b) =>
      [
        findingKinds.indexOf(a.kind) - findingKinds.indexOf(b.kind),
        a.at.row - b.at.row,
        a.at.column - b.at.column,
      ].find((n) => n !== 0) ?? 0,
  )
}
export interface Run extends Finding {
  readonly to: number
  readonly here: string | undefined
}
export function runsOf(list: readonly Finding[]): readonly Run[] {
  const runs: Run[] = []
  for (const f of list) {
    const last = runs.at(-1),
      joins = last?.sheet === f.sheet && last.says === f.says && last.at.row === f.at.row && last.to + 1 === f.at.column
    if (joins)
      runs[runs.length - 1] = {
        ...last,
        to: f.at.column,
        here: writeBox({ fromRow: f.at.row, toRow: f.at.row, fromColumn: last.at.column, toColumn: f.at.column }),
      }
    else runs.push({ ...f, to: f.at.column, here: undefined })
  }
  return runs
}
