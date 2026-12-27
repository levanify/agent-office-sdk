import type { UserText } from '@office/core'
import type { Area, Result, Scalar } from '../model/cell.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { agree, sameScalar } from './agreeing.ts'
import { resultOf, type CellNode } from './cell-node.ts'
import type { Before, Evaluation } from './evaluation.ts'
import { areaOfBox } from './formula-reference.ts'
import { roomFor } from './room.ts'
import type { ChangedCell } from './rust-answers.ts'
import type { Workings } from './workings.ts'

export interface PlacedCell {
  readonly sheet: SheetId
  readonly row: RowKey
  readonly column: ColumnKey
}
export interface StartingValue extends PlacedCell {
  readonly value: Scalar
}
export interface MovedMoment {
  readonly to: UserText | null
  readonly from: UserText | null
}
export interface Spilled {
  readonly from: { readonly row: RowKey; readonly column: ColumnKey } | undefined
  readonly area: Area | undefined
}
export interface MovedResult extends PlacedCell {
  readonly before: Result | undefined
  readonly after: Result | undefined
  readonly spill: { readonly before: Spilled; readonly after: Spilled } | undefined
}
export interface Difference extends PlacedCell {
  readonly saved: Scalar
  readonly calculated: Scalar
}
export class ResultWriter {
  readonly #book: Workbook
  readonly #evaluation: Evaluation
  readonly #workings: () => Workings
  constructor(book: Workbook, evaluation: Evaluation, workings: () => Workings) {
    this.#book = book
    this.#evaluation = evaluation
    this.#workings = workings
  }
  readonly confirm = (sheet: SheetId, row: RowKey, column: ColumnKey): void => {
    if (this.#book.confirm(sheet, row, column)) return
    const before = this.#book.sheet(sheet)?.cell(row, column)?.result
    if (before?.state === 'saved')
      this.#book.putResult(sheet, row, column, { state: 'calculated', value: before.value })
  }
  settleQuietly(node: CellNode): void {
    const { sheetId, rowKey, columnKey } = node.at
    if (node.state === 'calculated' && this.#book.confirm(sheetId, rowKey, columnKey)) return
    const cell = this.#workings().cells.cellOf(node),
      before = cell?.result
    if (cell === undefined) return
    if (node.state === 'calculated' && before?.state === 'saved')
      this.#book.putResult(sheetId, rowKey, columnKey, { state: 'calculated', value: before.value })
    else if (node.state !== 'calculated' && node.state !== before?.state)
      this.#book.putResult(sheetId, rowKey, columnKey, resultOf(node))
  }

  writtenByRust(changed: readonly ChangedCell[], beside: Iterable<CellNode>): readonly MovedResult[] {
    const { cells, desk } = this.#workings(),
      others = new Set(beside),
      moved: MovedResult[] = []
    this.#evaluation.rememberDraws(desk.asking('draws'))
    cells.calculated()
    for (const cell of changed) {
      const node = cells.awake(cell)
      if (node === undefined) {
        const done = this.writeAsleep(cell)
        if (done !== undefined) moved.push(done)
        continue
      }
      others.add(node)
      if (!node.calculates) continue
      node.value = cell.value
      node.state = 'calculated'
    }
    for (const node of others) {
      const done = this.write(node, true)
      if (done !== undefined) moved.push(done)
    }
    return moved
  }
  written(others: readonly CellNode[], same: (was: Before, node: CellNode) => boolean): readonly MovedResult[] {
    this.#evaluation.rememberDraws(this.#workings().desk.asking('draws'))
    this.#workings().cells.calculated()
    const moved: MovedResult[] = [],
      { before } = this.#evaluation
    const write = (node: CellNode, changed: boolean): void => {
      const done = this.write(node, changed)
      if (done !== undefined) moved.push(done)
    }
    for (const [node, was] of before) {
      const changed = !same(was, node)
      if (changed || node.kind === 'spilling' || node.kind === 'shown' || node.kind === 'typed') write(node, changed)
    }
    for (const node of new Set(others)) if (!before.has(node)) write(node, true)
    return moved
  }
  #noted: MovedResult[] = []
  get noted(): readonly MovedResult[] {
    return this.#noted
  }
  startNoting(): void {
    this.#noted = []
  }
  #note(moved: MovedResult): MovedResult {
    this.#noted.push(moved)
    return moved
  }
  writeAsleep({ sheet: number, row, column, value }: ChangedCell): MovedResult | undefined {
    const sheet = this.#workings().cells.sheet(number),
      rowKey = sheet?.rows.keyAt(row),
      columnKey = sheet?.columns.keyAt(column)
    if (sheet === undefined || rowKey === undefined || columnKey === undefined) return undefined
    const cell = sheet.cell(rowKey, columnKey),
      before = cell?.result,
      after: Result = { state: 'calculated', value }
    if (before !== undefined && sameResult(before, after)) return undefined
    if (cell?.spilledFrom === undefined) this.#book.putResult(sheet.id, rowKey, columnKey, after)
    else this.#book.putSpill(sheet.id, rowKey, columnKey, cell.spilledFrom, after)
    return this.#note({ sheet: sheet.id, row: rowKey, column: columnKey, before, after, spill: undefined })
  }
  write(node: CellNode, changed: boolean): MovedResult | undefined {
    const moved = this.#written(node, changed)
    return moved && this.#note(moved)
  }
  #written(node: CellNode, changed: boolean): MovedResult | undefined {
    const { cells } = this.#workings(),
      cell = cells.cellOf(node),
      sheet = cells.sheet(node.at.sheet),
      { sheetId, rowKey, columnKey } = node.at,
      before = cell?.result
    if (node.kind === 'typed') {
      if (cell?.spilledFrom === undefined) return undefined
      this.#book.putSpill(sheetId, rowKey, columnKey, undefined, undefined)
      return {
        ...placeOf(node),
        before,
        after: undefined,
        spill: { before: { from: cell.spilledFrom, area: undefined }, after: { from: undefined, area: undefined } },
      }
    }
    const next = resultOf(node),
      after = !changed || (before !== undefined && next !== undefined && sameResult(before, next)) ? before : next
    if (node.kind === 'shown' && node.owner !== undefined) {
      const from = { row: node.owner.at.rowKey, column: node.owner.at.columnKey },
        had = cell?.spilledFrom
      if (after === before && had?.row === from.row && had.column === from.column) return undefined
      this.#book.putSpill(sheetId, rowKey, columnKey, from, after)
      return {
        ...placeOf(node),
        before,
        after,
        spill:
          had === undefined
            ? { before: { from: undefined, area: undefined }, after: { from, area: undefined } }
            : undefined,
      }
    }
    const block = this.#evaluation.sizeOf(node),
      area = block === undefined || sheet === undefined ? undefined : areaOfBox(sheet, roomFor(node, block)),
      had = cell?.formula?.area
    const grown =
      node.kind === 'spilling' &&
      !sameArea(had, area) &&
      !(area === undefined && had !== undefined && had.fromRow === had.toRow && had.fromColumn === had.toColumn)
    if (after === before && !grown) return undefined
    if (after !== before) this.#book.putResult(sheetId, rowKey, columnKey, after)
    if (grown) this.#book.putSpillArea(sheetId, rowKey, columnKey, area)
    return {
      ...placeOf(node),
      before,
      after,
      spill: grown ? { before: { from: undefined, area: had }, after: { from: undefined, area } } : undefined,
    }
  }
}
const sameArea = (a: Area | undefined, b: Area | undefined): boolean =>
  a === b ||
  (a !== undefined &&
    b !== undefined &&
    a.fromRow === b.fromRow &&
    a.toRow === b.toRow &&
    a.fromColumn === b.fromColumn &&
    a.toColumn === b.toColumn)
const valueOf = (result: Result): Scalar =>
  'value' in result ? result.value : 'lastKnown' in result ? result.lastKnown : null
const sameResult = (a: Result, b: Result): boolean => a.state === b.state && sameScalar(valueOf(a), valueOf(b))
export const placeOf = ({ at }: CellNode): PlacedCell => ({ sheet: at.sheetId, row: at.rowKey, column: at.columnKey })
export const differs = (node: CellNode, was: Before): boolean =>
  node.state === 'calculated' &&
  ((was.state !== 'saved' && was.state !== 'calculated') || !agree(was.value, node.value))

const spillOver = (first: MovedResult['spill'], last: MovedResult['spill']): MovedResult['spill'] =>
  first === undefined || last === undefined ? (last ?? first) : { before: first.before, after: last.after }
export function joinedMoves(first: readonly MovedResult[], last: readonly MovedResult[]): readonly MovedResult[] {
  const nameOf = ({ sheet, row, column }: PlacedCell): string => `${sheet}:${row}:${column}`,
    all = new Map(first.map((moved) => [nameOf(moved), moved]))
  for (const moved of last) {
    const known = all.get(nameOf(moved)),
      before = known === undefined ? moved.before : known.before,
      spill = spillOver(known?.spill, moved.spill),
      isBack =
        spill === undefined &&
        (before === undefined || moved.after === undefined ? before === moved.after : sameResult(before, moved.after))
    if (isBack) all.delete(nameOf(moved))
    else all.set(nameOf(moved), { ...moved, before, spill })
  }
  return [...all.values()]
}
