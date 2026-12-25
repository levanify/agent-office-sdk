import { watched } from '../model/watched.ts'
import { iterationAt } from '../calculator/iteration-at.ts'
import { columnLetters, writeBox } from '../model/address.ts'
import { fixedArrayBox } from '../model/fixed-array.ts'
import { spillBlocker } from '../calculator/spill-blocker.ts'
import { lockedCell } from '../model/inherited-style.ts'
import { checkboxState } from '../model/checkbox-state.ts'
import { boxIn } from '../model/boxes.ts'
import { holdsCells } from '../model/holds-cells.ts'
import type { CellReply, PersonId } from '@office/core'
import { formatNumber } from '@office/draw'
import { calculatorOf } from '../calculator/calculate.ts'
import { savedBy, vendorsIn } from '../calculator/vendor-functions.ts'
import { loadFormula, writeFormula } from '../calculator/formula-text.ts'
import { pictureIn, shownValue, type Cell, type Result, type Scalar } from '../model/cell.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

export interface Spot {
  readonly sheet: SheetReader
  readonly row: number
  readonly column: number
}
export function cellAt({ sheet, row, column }: Spot): Cell | undefined {
  const r = sheet.rows.keyAt(row),
    c = sheet.columns.keyAt(column)
  return r === undefined || c === undefined ? undefined : sheet.cell(r, c)
}
export const textOf = (book: WorkbookReader, value: Scalar, cell: Cell): string =>
  value === null
    ? ''
    : typeof value === 'object'
      ? value.error
      : formatNumber(value, book.style(cell.style).numberFormat, { date1904: book.calculation.date1904 }).text
export const shownText = (book: WorkbookReader, cell: Cell | undefined): string =>
  cell === undefined ? '' : textOf(book, shownValue(cell), cell)
export const formulaText = (book: WorkbookReader, { sheet, row, column }: Spot, cell: Cell): string | undefined =>
  cell.formula === undefined ? undefined : `=${writeFormula(cell.formula, { book, sheet, row, column })}`
const said = (value: Scalar): Pick<CellReply, 'value' | 'error'> =>
  value !== null && typeof value === 'object' ? { error: value.error } : { value }
const last = (value: Scalar): Pick<CellReply, 'lastKnown'> => ({
  lastKnown: value !== null && typeof value === 'object' ? value.error : value,
})
function resultReply(result: Result | undefined): CellReply {
  switch (result?.state) {
    case undefined:
    case 'missing':
      return { state: 'missing' }
    case 'calculated':
    case 'saved':
      return { state: result.state, ...said(result.value) }
    case 'may_be_old':
    case 'out_of_date':
      return { state: result.state, ...last(result.lastKnown) }
  }
}
export function cellReply(book: WorkbookReader, spot: Spot, cell = cellAt(spot)): CellReply {
  const value = valueOfCell(book, spot, cell),
    reply: CellReply = watched(spot.sheet, spot.row, spot.column) ? { ...value, watched: true } : value
  for (const rule of spot.sheet.parts.inputRules)
    if (
      rule.checkbox !== undefined &&
      rule.areas.some((area) => {
        const box = boxIn(spot.sheet, area)
        return (
          box !== undefined &&
          spot.row >= box.fromRow &&
          spot.row <= box.toRow &&
          spot.column >= box.fromColumn &&
          spot.column <= box.toColumn
        )
      })
    ) {
      const state = checkboxState(rule.checkbox, shownValue(cell))
      return {
        ...reply,
        checkbox: {
          ...rule.checkbox,
          on: state === 'checked',
          state,
        },
      }
    }
  return reply
}
export function vendorsOf(book: WorkbookReader, spot: Spot, cell: Cell): Pick<CellReply, 'savedFrom' | 'restsOn'> {
  const own = cell.formula === undefined ? [] : vendorsIn(cell.formula)
  if (own.length > 0) return { savedFrom: savedBy(own) }
  const row = spot.sheet.rows.keyAt(spot.row),
    column = spot.sheet.columns.keyAt(spot.column)
  if (row === undefined || column === undefined || (cell.formula === undefined && cell.spilledFrom === undefined))
    return {}
  const under = calculatorOf(book)?.vendorsUnder({ sheet: spot.sheet.id, row, column }) ?? []
  return under.length === 0 ? {} : { restsOn: [...under] }
}
function valueOfCell(book: WorkbookReader, spot: Spot, cell: Cell | undefined): CellReply {
  if (cell === undefined || (cell.formula === undefined && cell.spilledFrom === undefined && cell.typed === null))
    return { state: 'empty' }
  const inside = pictureIn(cell),
    picture = inside === undefined ? undefined : { description: inside.about },
    formula = formulaText(book, spot, cell),
    reply: CellReply =
      formula === undefined && cell.spilledFrom === undefined
        ? { state: 'typed', ...said(shownValue(cell)), ...(picture === undefined ? {} : { picture }) }
        : resultReply(cell.result),
    value = shownValue(cell),
    shown = typeof value === 'number' ? shownText(book, cell) : undefined,
    plain = typeof value === 'number' ? String(value) : undefined
  const iteration = formula === undefined ? undefined : iterationAt(book, spot.sheet, spot)
  const fixed = fixedArrayBox(spot.sheet, cell),
    vendors = vendorsOf(book, spot, cell)
  const blocked = reply.error === '#SPILL!' && formula !== undefined ? spillBlocker(book, spot.sheet, spot) : undefined
  return {
    ...reply,
    ...(fixed === undefined
      ? {}
      : { fixedArray: { range: writeBox(fixed), origin: columnLetters(fixed.fromColumn) + fixed.fromRow } }),
    ...(iteration === undefined ? {} : { iteration }),
    ...vendors,
    ...(blocked === undefined ? {} : { spillBlocker: blocked }),
    ...(cell.rich === undefined ? {} : { runs: [...cell.rich] }),
    ...(shown === undefined || shown === plain || reply.state === 'missing' ? {} : { shown }),
    ...(formula === undefined ? {} : { formula }),
  }
}

export function withRangeAccess(
  book: WorkbookReader,
  spot: Spot,
  cell: CellReply,
  editor: PersonId | undefined,
): CellReply {
  const { sheet, row, column } = spot
  let covered = false
  for (const rule of sheet.parts.rangePolicies ?? []) {
    const box = boxIn(sheet, rule.area)
    if (box === undefined || box.fromRow > box.toRow || box.fromColumn > box.toColumn)
      return { ...cell, rangeAccess: 'denied' }
    if (row < box.fromRow || column < box.fromColumn || row > box.toRow || column > box.toColumn) continue
    if (editor === undefined || !rule.grants.includes(editor)) return { ...cell, rangeAccess: 'denied' }
    covered = true
  }
  if (!covered) return cell
  const r = sheet.rows.keyAt(row),
    c = sheet.columns.keyAt(column)
  const allowed =
    r !== undefined &&
    c !== undefined &&
    holdsCells(book, sheet) &&
    (sheet.parts.protection === null || !lockedCell(book, sheet, r, c))
  return { ...cell, rangeAccess: allowed ? 'allowed' : 'denied' }
}
export function inspectCell(book: WorkbookReader, spot: Spot, cell: Cell | undefined): CellReply {
  const { sheet } = spot,
    { protection } = sheet.parts,
    row = sheet.rows.keyAt(spot.row),
    column = sheet.columns.keyAt(spot.column)
  const note = sheet.parts.notes.find((item) => item.row === row && item.column === column)
  const value: CellReply = {
    ...(note === undefined ? {} : { note: note.text }),
    ...cellReply(book, spot, cell),
    ...(book.structure === undefined
      ? {}
      : { structure: { allowed: [...book.structure.allowed], managed: book.structure.managed === true } }),
    ...(protection === null || row === undefined || column === undefined
      ? {}
      : { protection: { allowed: [...protection.allowed], locked: lockedCell(book, sheet, row, column) } }),
  }
  const line = spot.sheet.parts.sparklines.find(
    (s) =>
      spot.sheet.rows.positionOf(s.at.fromRow) === spot.row &&
      spot.sheet.columns.positionOf(s.at.fromColumn) === spot.column,
  )
  return line === undefined
    ? value
    : {
        ...value,
        sparkline: {
          kind: line.kind === 'stacked' ? 'winLoss' : line.kind,
          shared: line.group !== undefined,
          empty: line.empty ?? 'gap',
          markers: line.markers,
          axis: line.axis,
          ...(line.least === undefined ? {} : { least: line.least }),
          ...(line.most === undefined ? {} : { most: line.most }),
          ...(line.width === undefined ? {} : { width: line.width }),
          ...(line.backwards === undefined ? {} : { backwards: true }),
          source: writeFormula(loadFormula(line.source), { book, ...spot }),
        },
      }
}
