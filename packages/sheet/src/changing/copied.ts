import { countedValue } from '../calculator/shown-digits.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { storeFormula } from '../calculator/formula-text.ts'
import type { Box } from '../model/address.ts'
import { areaIn, boxIn, crosses, shifted } from '../model/boxes.ts'
import { type Area, type Cell, type Formula, type FormulaPart, type Scalar } from '../model/cell.ts'
import type { ColumnKey, RowKey } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { Here } from './edit-parts.ts'
import { joinedText } from './follow.ts'
import { lastingScalar } from './lasting.ts'
import { fits, frozenContent, LookList, shiftedContent, type Pasted, type Shift, type Taken } from './paste.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import type { Content } from './step.ts'
import type { Located } from './where.ts'
import { cannotCalculate, type Write } from './writes.ts'
import type { Spot } from './writing.ts'

export interface CopyAsked { readonly what: 'everything' | 'values' | 'formulas' | 'formats'; readonly swap?: boolean | undefined; readonly skipBlanks?: boolean | undefined; readonly visibleOnly?: boolean | undefined; readonly combine?: Sum | undefined }
type Sum = 'add' | 'subtract' | 'multiply' | 'divide'
export interface Copied { readonly pasted: Pasted; readonly blocks: readonly Area[]; readonly onItself: boolean }
const most = 2_000_000
const signs: Readonly<Record<Sum, string>> = { add: '+', subtract: '-', multiply: '*', divide: '/' }
const isBlank = (cell: Cell | undefined): boolean => cell === undefined || cell.typed === null && cell.formula === undefined && cell.spilledFrom === undefined
function clipped({ sheet, box, whole }: Located): Box {
  const { rows, columns } = sheet.used
  return whole === 'rows' ? { ...box, toColumn: Math.max(1, columns) } : whole === 'columns' ? { ...box, toRow: Math.max(1, rows) } : box
}
const span = (from: number, to: number): readonly number[] => Array.from({ length: to - from + 1 }, (_, i) => from + i)
const styleAt = (sheet: SheetReader, { row, column }: Spot): number => sheet.cell(row, column)?.style ?? inheritedStyle(sheet, row, column)

export function copied(book: WorkbookReader, from: Located, to: Located, asked: CopyAsked): Copied | Refusal<'invalid' | 'unsupported'> {
  const source = clipped(from), rows = span(source.fromRow, source.toRow).filter((r) => asked.visibleOnly !== true || !hiddenRow(from.sheet, r)), columns = span(source.fromColumn, source.toColumn).filter((c) => asked.visibleOnly !== true || !hiddenColumn(from.sheet, c))
  const taken = asked.swap === true ? { rows: columns, columns: rows } : { rows, columns }, size: Box = { fromRow: 1, fromColumn: 1, toRow: taken.rows.length, toColumn: taken.columns.length }, { down, across } = fits(size, clipped(to))
  if (rows.length === 0 || columns.length === 0) return refuse('invalid', 'All of those cells are hidden')
  if (rows.length * columns.length * down * across > most) return refuse('invalid', `That is more than ${most} cells. Copy a smaller range`)
  const writes: Write[] = [], looks = new LookList(), blocks: Area[] = [], takenRows = new Set(rows), takenColumns = new Set(columns)
  const copying: Taken = { box: asked.visibleOnly === true ? undefined : source, has: (s) => takenRows.has(from.sheet.rows.positionOf(s.row) ?? 0) && takenColumns.has(from.sheet.columns.positionOf(s.column) ?? 0) }
  for (const d of span(0, down - 1)) for (const a of span(0, across - 1)) {
    const top = to.box.fromRow + d * taken.rows.length, left = to.box.fromColumn + a * taken.columns.length, rowKeys = taken.rows.map((_, i) => to.sheet.rows.keyAt(top + i)), columnKeys = taken.columns.map((_, i) => to.sheet.columns.keyAt(left + i))
    const block = areaIn(to.sheet, shifted(size, top - 1, left - 1))
    if (block === undefined) return refuse('invalid', 'The copy does not fit on the sheet there')
    blocks.push(block)
    for (const [i, row] of rowKeys.entries()) for (const [j, column] of columnKeys.entries()) {
      const r = asked.swap === true ? rows[j] : rows[i], c = asked.swap === true ? columns[i] : columns[j]
      if (row === undefined || column === undefined || r === undefined || c === undefined) continue
      const spot = at(from.sheet, r, c), cell = spot === undefined ? undefined : from.sheet.cell(spot.row, spot.column), target = to.sheet.cell(row, column)
      if (spot === undefined || asked.skipBlanks === true && isBlank(cell)) continue
      if (asked.what === 'everything' || asked.what === 'formats') { const look = styleAt(from.sheet, spot); if (look !== styleAt(to.sheet, { row, column })) looks.add(book, { row, column }, look) }
      if (asked.what === 'formats') continue
      const by = { rows: top + i - r, columns: left + j - c }, made = asked.combine !== undefined ? combined(book, cell, target, asked.combine) : asked.what === 'values' ? (cell === undefined ? {} : frozenContent(book, cell) ?? {}) : asked.swap === true ? turnedContent(book, cell, spot, { r, c, row: top + i, column: left + j }, { by, from: from.sheet, to: to.sheet, taken: { ...copying, box: undefined } }) : shiftedContent(book, cell, spot, { by, from: from.sheet, to: to.sheet, taken: copying })
      if (isRefusal(made)) return made
      if (made !== undefined && !(isEmpty(made) && isBlank(target))) writes.push({ row, column, content: made })
    }
  }
  const found = looks.looks
  return { blocks, onItself: from.sheet === to.sheet && blocks.some((b) => { const box = boxIn(to.sheet, b); return box !== undefined && crosses(box, source) }), pasted: { sheet: to.sheet.id, writes, ...(found === undefined ? {} : { looks: found }) } }
}
const isEmpty = (content: Content): boolean => content.typed === undefined && content.formula === undefined && content.rich === undefined && content.spilledFrom === undefined
const at = (sheet: SheetReader, r: number, c: number): { readonly row: RowKey; readonly column: ColumnKey } | undefined => { const row = sheet.rows.keyAt(r), column = sheet.columns.keyAt(c); return row === undefined || column === undefined ? undefined : { row, column } }
const hiddenRow = (sheet: SheetReader, r: number): boolean => { const key = sheet.rows.keyAt(r); return key !== undefined && sheet.rowSizes.get(key)?.hidden === true }
const hiddenColumn = (sheet: SheetReader, c: number): boolean => { const key = sheet.columns.keyAt(c); return key !== undefined && sheet.columnSizes.get(key)?.hidden === true }

function combined(book: WorkbookReader, cell: Cell | undefined, target: Cell | undefined, by: Sum): Content | undefined | Refusal<'unsupported'> {
  const value = countedValue(book, cell) ?? 0, there = countedValue(book, target) ?? 0
  if (typeof value !== 'number') return undefined
  if (target?.formula !== undefined) {
    const formula: Formula = { ...target.formula, kind: target.formula.kind === 'dynamic' ? 'dynamic' : 'plain', area: undefined, parts: joinedText(['(', ...target.formula.parts, `)${signs[by]}${value < 0 ? `(${value})` : value}`]) }
    return cannotCalculate(book, formula) ?? { formula: storeFormula(formula) }
  }
  return typeof there === 'number' ? { typed: lastingScalar(worked(there, value, by)) } : undefined
}
function worked(a: number, b: number, by: Sum): Scalar {
  switch (by) {
    case 'add': return a + b
    case 'subtract': return a - b
    case 'multiply': return a * b
    case 'divide': return b === 0 ? { error: '#DIV/0!' } : a / b
  }
}
interface Turn { readonly r: number; readonly c: number; readonly row: number; readonly column: number }
function turnedContent(book: WorkbookReader, cell: Cell | undefined, spot: Spot, turn: Turn, shift: Shift): Content | Refusal<'unsupported'> {
  const { from, to } = shift
  if (cell?.formula === undefined || cell.formula.kind === 'data_table') return shiftedContent(book, cell, spot, shift)
  const parts = cell.formula.parts.map((part): FormulaPart => {
    if (typeof part === 'string') return part
    const on = part.sheet === undefined ? from : book.sheet(part.sheet), land = part.sheet === undefined ? to : on, box = on === undefined ? undefined : boxIn(on, part.area)
    if (on === undefined || land === undefined || box === undefined) return part
    const corner = (r: number, c: number, fixedRow: boolean, fixedColumn: boolean): readonly [number, number] => (fixedRow && fixedColumn ? [r, c] : fixedRow ? [r, c + turn.column - turn.c] : fixedColumn ? [r + turn.row - turn.r, c] : [turn.row + c - turn.c, turn.column + r - turn.r])
    const [r1, c1] = corner(box.fromRow, box.fromColumn, part.fixed.fromRow, part.fixed.fromColumn), [r2, c2] = corner(box.toRow, box.toColumn, part.fixed.toRow, part.fixed.toColumn)
    const next = { fromRow: Math.min(r1, r2), toRow: Math.max(r1, r2), fromColumn: Math.min(c1, c2), toColumn: Math.max(c1, c2) }, area = next.fromRow < 1 || next.fromColumn < 1 ? undefined : areaIn(land, next)
    return area === undefined ? '#REF!' : { ...part, area }
  })
  const formula: Formula = { ...cell.formula, parts: joinedText(parts), area: cell.formula.kind === 'array' ? areaIn(to, { fromRow: turn.row, toRow: turn.row, fromColumn: turn.column, toColumn: turn.column }) : undefined }
  return cannotCalculate(book, formula) ?? { formula: storeFormula(formula) }
}
export function copiedSpots({ sheet, box }: Here): readonly Spot[] {
  const found: Spot[] = [], { rows, columns } = sheet.used
  for (const r of span(box.fromRow, Math.min(box.toRow, rows))) for (const c of span(box.fromColumn, Math.min(box.toColumn, columns))) { const spot = at(sheet, r, c); if (spot !== undefined && sheet.cell(spot.row, spot.column) !== undefined) found.push(spot) }
  return found
}
