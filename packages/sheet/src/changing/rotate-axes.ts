import { heldChart, plottedBy, referencesIn } from '../calculator/chart-cells.ts'
import { loadFormula } from '../calculator/formula-text.ts'
import { isRefusal, placeFrom, record, refuse, type Refusal } from '@office/core'
import { Schema } from 'effect'
import type { Box } from '../model/address.ts'
import { areaIn, boxIn, contains, crosses } from '../model/boxes.ts'
import { Area, type Formula } from '../model/cell.ts'
import { SheetId } from '../model/ids.ts'
import type { Workbook } from '../model/open-workbook.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { whyNotShift } from './holds-positions.ts'
import { pivotBoxes } from './pivots.ts'
import { blocksOf } from './splitting.ts'
import { Touches } from './touching.ts'
import { locate } from './where.ts'

const reasons = ['deleted', 'invalid', 'not_allowed', 'unsupported', 'would_split'] as const
type No = Refusal<(typeof reasons)[number]>
const stored = record({ sheet: SheetId, axis: Schema.Literals(['rows', 'columns']), left: Area, right: Area })
export type Exchange = typeof stored.Type
const first = (axis: Exchange['axis'], box: Box) => (axis === 'rows' ? box.fromRow : box.fromColumn)
const last = (axis: Exchange['axis'], box: Box) => (axis === 'rows' ? box.toRow : box.toColumn)

export function ordered(book: WorkbookReader, range: string, before: string): Exchange | Refusal<'invalid'> {
  const source = locate(book, range),
    target = locate(book, before)
  if (isRefusal(source)) return refuse('invalid', source.message)
  if (isRefusal(target)) return refuse('invalid', target.message)
  const { whole: axis, sheet, area, box } = source
  if (
    (axis !== 'rows' && axis !== 'columns') ||
    target.sheet.id !== sheet.id ||
    target.whole !== axis ||
    first(axis, target.box) !== last(axis, target.box)
  )
    return refuse('invalid', 'Name whole rows or columns and one destination of the same kind on that sheet')
  const start = first(axis, box),
    end = last(axis, box),
    dest = first(axis, target.box)
  if (dest >= start && dest <= end + 1) return refuse('invalid', 'Choose a destination outside the current position')
  const from = dest < start ? dest : end + 1,
    to = dest < start ? start - 1 : dest - 1
  const other = areaIn(
    sheet,
    axis === 'rows' ? { ...box, fromRow: from, toRow: to } : { ...box, fromColumn: from, toColumn: to },
  )
  if (other === undefined) return refuse('invalid', 'The range is outside the sheet')
  return { sheet: sheet.id, axis, left: dest < start ? other : area, right: dest < start ? area : other }
}
function splitsReferences(book: WorkbookReader, sheet: SheetReader, axis: Exchange['axis'], a: Box, b: Box): boolean {
  const start = first(axis, a),
    mid = first(axis, b),
    end = last(axis, b)
  const splits = (box: Box | undefined) => {
    if (box === undefined) return false
    const lo = Math.min(first(axis, box), last(axis, box)),
      hi = Math.max(first(axis, box), last(axis, box))
    if (lo < start && hi > end) return false
    return (lo < start && hi >= start) || (lo < mid && hi >= mid) || (lo <= end && hi > end)
  }
  const crossesBoundary = (formula: Formula, home: SheetId | undefined) =>
    formula.parts.some((part) => {
      if (typeof part === 'string' || part.shape === 'cell' || (part.shape !== 'range' && part.shape !== axis))
        return false
      if (part.lastSheet === undefined && (part.sheet ?? home ?? sheet.id) !== sheet.id) return false
      return splits(boxIn(sheet, part.area))
    })
  for (const name of book.names) if (crossesBoundary(loadFormula(name.means), name.sheet)) return true
  for (const other of book.sheets) {
    for (const sparkline of other.parts.sparklines)
      if (crossesBoundary(loadFormula(sparkline.source), other.id)) return true
    for (const pivot of other.parts.pivots ?? [])
      if (pivot.source === sheet.id && pivot.sourceArea !== undefined && splits(boxIn(sheet, pivot.sourceArea)))
        return true
    for (const drawing of other.parts.drawings) {
      const chart = heldChart(drawing)
      if (chart === undefined) continue
      for (const reference of referencesIn(chart.xml)) {
        for (const source of plottedBy(book, reference) ?? []) {
          if (source.sheet.id !== sheet.id || (axis === 'rows' ? source.rowsWhole : source.columnsWhole)) continue
          if (splits(source.box)) return true
        }
      }
    }
    for (const row of other.filledRows.values())
      for (const cell of row.values()) {
        if (cell.formula !== undefined && crossesBoundary(cell.formula, other.id)) return true
      }
    for (const rule of other.parts.inputRules)
      for (const formula of [rule.first, rule.second]) {
        if (formula !== undefined && crossesBoundary(loadFormula(formula), other.id)) return true
      }
    for (const rule of other.parts.formatRules)
      for (const formula of rule.formulas) {
        if (crossesBoundary(loadFormula(formula), other.id)) return true
      }
  }
  return false
}
function check(book: WorkbookReader, { sheet: id, axis, left, right }: Exchange): No | undefined {
  const sheet = book.sheet(id)
  if (sheet === undefined) return refuse('deleted', 'The sheet has been removed')
  const a = boxIn(sheet, left),
    b = boxIn(sheet, right)
  if (a === undefined || b === undefined || last(axis, a) + 1 !== first(axis, b))
    return refuse('deleted', 'The rows or columns have changed since this move')
  const blocked = whyNotShift(book)
  if (blocked !== undefined) return refuse('unsupported', blocked.message)
  const parts = sheet.parts
  if (parts.protection !== null) return refuse('not_allowed', 'Unprotect the sheet before rearranging whole lines')
  const intact = (box: Box) => [a, b].every((band) => !crosses(band, box) || contains(band, box))
  const regions = [
    ...parts.merges,
    ...parts.links.map((link) => link.area),
    ...parts.inputRules.flatMap((r) => r.areas),
    ...parts.formatRules.flatMap((r) => r.areas),
    ...parts.tables.map((t) => t.area),
    ...(parts.filter === null ? [] : [parts.filter.area]),
  ]
  for (const region of regions) {
    const box = boxIn(sheet, region)
    if (box !== undefined && !intact(box))
      return refuse('would_split', 'Move the complete merged range, validation rule, format rule, filter or table')
  }
  for (const box of [...blocksOf(sheet).map((block) => block.box), ...pivotBoxes(book, sheet)]) {
    if (!intact(box)) return refuse('would_split', 'This move splits an array, sensitivity table or pivot')
  }
  if (splitsReferences(book, sheet, axis, a, b))
    return refuse(
      'would_split',
      'This move crosses a range used by a formula, name, chart, sparkline or pivot. Move the complete range together',
    )
  return undefined
}
export const exchange = {
  stored,
  refuses: reasons,
  version: 1,
  check,
  touches: (book: WorkbookReader, { sheet: id, left, right }: Exchange) => {
    const sheet = book.sheet(id),
      touches = new Touches(book)
    if (sheet !== undefined)
      for (const area of [left, right]) {
        const box = boxIn(sheet, area)
        if (box !== undefined) touches.boxes(sheet, [box], 'writes', 'existence')
      }
    return touches.done({ uses: placeFrom(id), what: 'existence' })
  },
} as const
export function swapped(book: Workbook, move: Exchange): Exchange {
  const { sheet: id, axis, left, right } = move,
    sheet = book.sheet(id)
  if (sheet === undefined) throw new Error('No sheet for the checked move')
  const a = boxIn(sheet, left),
    b = boxIn(sheet, right)
  if (a === undefined || b === undefined) throw new Error('Missing rows or columns after checking the move')
  book.exchange(id, axis, first(axis, a), first(axis, b), last(axis, b) + 1)
  return { sheet: id, axis, left: right, right: left }
}
