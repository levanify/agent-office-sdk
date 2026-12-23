import { calculatorOf } from '../calculator/calculate.ts'
import { columnLetters, quotedSheet } from '../model/address.ts'
import { loadFormula } from '../calculator/formula-text.ts'
import { doubtWords, shownValue, type Cell, type Doubt, type Formula, type Result, type Scalar } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { affectedCells, cellAt, notCurrent, type Affected, type FormulaCell } from './affected-cells.ts'
import { FormulaReads } from './formula-reads.ts'
import { originalFile } from './read-workbook.ts'

export const picturesLeftOut = 'Pictures inside cells were left out. Each such cell holds #VALUE! instead.'
export type Copy = 'full' | 'clean' | 'numbers' | 'refresh'
export interface NotCurrent {
  readonly sheet: SheetId
  readonly place: string
  readonly state: Doubt
  readonly lastKnown: Scalar | undefined
  readonly formulaRemoved: boolean
  readonly noted: boolean
  readonly confirmable?: true
}
export interface CellNote {
  readonly row: number
  readonly column: number
  readonly text: string
}
export interface Leaving {
  readonly cell: (sheet: SheetId, row: number, column: number, cell: Cell) => Cell
  readonly notes: ReadonlyMap<SheetId, readonly CellNote[]>
  readonly notCurrent: readonly NotCurrent[]
  readonly recalculate: boolean
  readonly lostLinks: readonly string[]
}
export const mostNotes = 2_000
const mostNamed = 20
export function lostLinksNote(cells: readonly string[]): readonly string[] {
  if (cells.length === 0) return []
  const more = cells.length - mostNamed,
    named =
      cells.slice(0, mostNamed).join(', ') + (more > 0 ? ` and ${more} more ${more === 1 ? 'cell' : 'cells'}` : '')
  return [
    `This file has no link to the other workbook that ${named} used. This copy holds the last values instead of the formulas.`,
  ]
}

const missing = { error: '#N/A' } as const
const doubtOf = (result: Result | undefined): Doubt =>
  result === undefined || result.state === 'calculated' || result.state === 'saved' ? 'may_be_old' : result.state
export const shownText = (value: Scalar): string =>
  value === null
    ? ''
    : typeof value === 'object'
      ? value.error
      : typeof value === 'boolean'
        ? value
          ? 'TRUE'
          : 'FALSE'
        : String(value)
export function markedValue(cell: Cell): Scalar {
  if (!notCurrent(cell)) return shownValue(cell)
  const doubt = doubtOf(cell.result)
  return doubt === 'missing' ? missing : `${shownText(shownValue(cell))} (${doubtWords[doubt]})`
}
const valueOnly = (cell: Cell, value: Scalar): Cell => ({
  ...cell,
  typed: value,
  formula: undefined,
  result: undefined,
  spilledFrom: undefined,
})
const failed = (cell: Cell): Cell => ({
  ...cell,
  typed: null,
  rich: undefined,
  result: { state: 'saved', value: missing },
})
const place = (book: WorkbookReader, sheet: SheetId, row: number, column: number): string =>
  `${quotedSheet(book.sheet(sheet)?.name ?? '')}!${columnLetters(column)}${row}`

export function whatLeaves(book: WorkbookReader, copy: Copy): Leaving {
  const lost = readersOfOthers(book, linkedBooks(book)),
    lostLinks = [...lost.values()]
  if (copy === 'numbers') return { ...onlyNumbers(book), lostLinks }
  const found = affectedCells(book),
    outside = copy === 'clean' ? readersOfOthers(book, new Set()) : lost
  if (found === undefined)
    return {
      cell: (sheet, row, column, cell) =>
        outside.has(cellAt(sheet, row, column)) ? valueOnly(cell, shownValue(cell)) : cell,
      notes: new Map(),
      notCurrent: [],
      recalculate: false,
      lostLinks,
    }
  const alone = !found.addIns && !found.outside,
    fixed = alone || copy === 'refresh' ? new Set<string>() : fixedCells(found)
  for (const key of outside.keys()) if (found.affected.has(key)) fixed.add(key)
  const list = listOf(book, found, fixed)
  return {
    ...list,
    lostLinks,
    recalculate: alone,
    cell: (sheet, row, column, cell) => {
      const key = cellAt(sheet, row, column)
      if (!found.affected.has(key)) return outside.has(key) ? valueOnly(cell, shownValue(cell)) : cell
      return fixed.has(key) ? valueOnly(cell, missing) : failed(cell)
    },
  }
}
function fixedCells({ formulas, affected }: Affected): Set<string> {
  const fixed = new Set<string>()
  for (const key of affected) {
    const at = formulas.get(key)
    if (at !== undefined && (at.reads.swallows || at.reads.outside)) fixed.add(key)
  }
  return fixed
}
const mayLeave = (formula: Formula): boolean =>
  formula.parts.some((part) => typeof part === 'string' && part.includes('['))
const linkedBooks = (book: WorkbookReader): ReadonlySet<string> =>
  new Set([
    '0',
    ...(book.keptPart(originalFile) === undefined ? [] : book.outside)
      .filter((one) => one.part !== undefined)
      .map((one) => String(one.number)),
  ])
function readersOfOthers(book: WorkbookReader, linked: ReadonlySet<string>): ReadonlyMap<string, string> {
  const found = new Map<string, string>(),
    reads = new FormulaReads(book, linked),
    byName = book.names.some((one) => mayLeave(loadFormula(one.means)))
  for (const sheet of book.sheets)
    for (const [rowKey, cells] of sheet.filledRows)
      for (const [columnKey, cell] of cells) {
        const row = sheet.rows.positionOf(rowKey),
          column = sheet.columns.positionOf(columnKey)
        if (
          cell.formula !== undefined &&
          row !== undefined &&
          column !== undefined &&
          (byName || mayLeave(cell.formula)) &&
          reads.of(cell.formula, sheet).outside
        )
          found.set(cellAt(sheet.id, row, column), place(book, sheet.id, row, column))
      }
  return found
}
function listOf(
  book: WorkbookReader,
  { affected, formulas }: Affected,
  fixed: ReadonlySet<string>,
): Pick<Leaving, 'notes' | 'notCurrent'> {
  const notes = new Map<SheetId, CellNote[]>(),
    list: NotCurrent[] = []
  const inputs = new Set((calculatorOf(book)?.onlyExcel() ?? []).map((at) => cellAt(at.sheet, at.row, at.column)))
  let written = 0
  for (const sheet of book.sheets) {
    const taken = new Set([...sheet.parts.notes.map((n) => `${n.row}:${n.column}`), ...commented(book, sheet.id)]),
      own: CellNote[] = []
    for (const [rowKey, cells] of sheet.filledRows)
      for (const [columnKey, cell] of cells) {
        const row = sheet.rows.positionOf(rowKey),
          column = sheet.columns.positionOf(columnKey)
        if (row === undefined || column === undefined || !affected.has(cellAt(sheet.id, row, column))) continue
        const key = cellAt(sheet.id, row, column),
          state = doubtOf(cell.result),
          lastKnown = state === 'missing' ? undefined : shownValue(cell),
          formulaRemoved = fixed.has(key) && cell.formula !== undefined,
          noted = written < mostNotes && cell.formula !== undefined && !taken.has(`${rowKey}:${columnKey}`)
        if (noted) {
          own.push({ row, column, text: noteText(state, lastKnown, formulaRemoved, formulas.get(key)) })
          written++
        }
        const confirmable =
          (cell.result?.state === 'out_of_date' || cell.result?.state === 'may_be_old') &&
          inputs.has(cellAt(sheet.id, rowKey, columnKey))
        list.push({
          ...(confirmable ? { confirmable: true } : {}),
          sheet: sheet.id,
          place: place(book, sheet.id, row, column),
          state,
          lastKnown,
          formulaRemoved,
          noted,
        })
      }
    if (own.length > 0) notes.set(sheet.id, own)
  }
  return { notes, notCurrent: list }
}
function commented(book: WorkbookReader, sheet: SheetId): readonly string[] {
  return book.margin.comments.flatMap((c) => {
    const m = /^([^/]+)\/r_([0-9a-z]+):[^/]*\/c_([0-9a-z]+):/.exec(c.at)
    return m === null || m[1] !== sheet ? [] : [`${Number.parseInt(m[2] ?? '', 36)}:${Number.parseInt(m[3] ?? '', 36)}`]
  })
}
function noteText(state: Doubt, lastKnown: Scalar | undefined, removed: boolean, at: FormulaCell | undefined): string {
  const said =
    lastKnown === undefined
      ? 'This cell has no result yet.'
      : `The last result was ${shownText(lastKnown)}. It ${state === 'may_be_old' ? 'may be old' : 'is out of date'}.`
  return removed
    ? `${said} Its formula was left out of this copy, because ${at?.reads.outside === true ? 'it reads another workbook' : 'it could hide the missing number'}.`
    : `${said} It shows #N/A until it is calculated again.`
}
function onlyNumbers(book: WorkbookReader): Omit<Leaving, 'lostLinks'> {
  const list: NotCurrent[] = []
  for (const sheet of book.sheets)
    for (const [rowKey, cells] of sheet.filledRows)
      for (const [columnKey, cell] of cells) {
        const row = sheet.rows.positionOf(rowKey),
          column = sheet.columns.positionOf(columnKey)
        if (row === undefined || column === undefined || !notCurrent(cell)) continue
        const state = doubtOf(cell.result)
        list.push({
          sheet: sheet.id,
          place: place(book, sheet.id, row, column),
          state,
          lastKnown: state === 'missing' ? undefined : shownValue(cell),
          formulaRemoved: false,
          noted: false,
        })
      }
  return {
    cell: (_sheet, _row, _column, cell) =>
      cell.formula === undefined && cell.spilledFrom === undefined ? cell : valueOnly(cell, markedValue(cell)),
    notes: new Map(),
    notCurrent: list,
    recalculate: false,
  }
}
