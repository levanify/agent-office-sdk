import { Schema } from 'effect'
import { Cursor, type Pending } from './trace-cursor.ts'
import { isRefusal, namesInShort, refuse, type Refusal } from '@office/core'
import { PivotLookup } from '../model/pivot-status.ts'
import { placeOfCell, placeOfRows } from '../model/place.ts'
import {
  asTheyStand,
  fromLink,
  fromNowhere,
  isAskedFor,
  sourceInWords,
  type SourceKind,
  type TraceStep,
} from '@office/draw'
import { calculatorOf } from '../calculator/calculate.ts'
import { notCalculated } from '../calculator/error-flow.ts'
import { precedents } from '../calculator/trace.ts'
import { FormulaReads } from '../file/formula-reads.ts'
import type { Box } from '../model/address.ts'
import { boxIn, cellsIn } from '../model/boxes.ts'
import { shownValue, type Cell } from '../model/cell.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { formulaText, shownText } from './cell-reply.ts'
import { numbersIn, withoutSource } from './checks.ts'
import { CitedCells } from './cited-cells.ts'
import { boxName, cellName, notThere, spotAt, spotIn } from './places.ts'

export interface TraceAsk {
  readonly place: string | undefined
  readonly after: string | undefined
  readonly limit: number
  readonly only?: SourceKind | undefined
}
const workLimit = 4096,
  mostEmpty = 10_000
interface Page {
  readonly sources: readonly TraceStep[]
  readonly complete: boolean
  readonly stopped?: 'work_limit' | 'page_limit'
  readonly next?: string
}

interface Cited extends Pick<TraceStep, 'from' | 'kind' | 'link' | 'at'> {
  readonly shown?: string
}
interface Reach {
  readonly sheet: SheetReader
  readonly box: Box
}

class Tracing {
  readonly #steps: TraceStep[] = []
  readonly #pending: Pending[] = []
  #root = 0
  readonly #cited: CitedCells<Cited>
  readonly #book: WorkbookReader
  readonly #most: number
  readonly #done = new Set<string>()
  readonly #way = new Set<string>()
  readonly #pivots: PivotLookup
  readonly #reads: FormulaReads
  readonly #isAsked: (step: TraceStep) => boolean
  constructor(book: WorkbookReader, most: number, only: SourceKind | undefined) {
    this.#book = book
    this.#pivots = new PivotLookup(book)
    this.#most = most
    this.#isAsked = isAskedFor(only)
    this.#reads = new FormulaReads(book)
    this.#cited = new CitedCells(book, citedIn(book))
  }
  read({ sheet, box }: Reach, after: string | undefined): Page | Refusal {
    if (after !== undefined) {
      const cursor = Schema.decodeUnknownSync(Cursor)(JSON.parse(after))
      this.#root = cursor.root
      for (const item of cursor.pending) this.#pending.push(item)
      for (const id of cursor.done) this.#done.add(id)
      for (const id of cursor.way) this.#way.add(id)
      for (const step of cursor.ready) this.#steps.push(step)
    }
    const many = cellsIn(box),
      width = box.toColumn - box.fromColumn + 1
    const sparse =
      many <= mostEmpty
        ? undefined
        : [...sheet.filledRows]
            .flatMap(([r, line]) => {
              const row = sheet.rows.positionOf(r)
              if (row === undefined || row < box.fromRow || row > box.toRow) return []
              return [...line.keys()].flatMap((c) => {
                const column = sheet.columns.positionOf(c)
                return column === undefined || column < box.fromColumn || column > box.toColumn
                  ? []
                  : [(row - box.fromRow) * width + column - box.fromColumn]
              })
            })
            .sort((a, b) => a - b)
    const roots = sparse?.length ?? many
    let visited = 0
    while (this.#steps.length < this.#most && visited < workLimit) {
      const task = this.#pending.pop()
      if (task?.kind === 'end') {
        this.#way.delete(task.id)
        continue
      }
      if (task === undefined && this.#root >= roots) break
      visited++
      if (task === undefined) {
        const offset = sparse?.[this.#root] ?? this.#root
        this.#root++
        this.#cell(sheet, box.fromRow + Math.floor(offset / width), box.fromColumn + (offset % width), 0)
      } else {
        const on = this.#book.sheet(task.sheet)
        if (on === undefined) return refuse('changed_since', 'A sheet in this trace is gone. Start again')
        if (task.kind === 'cell') this.#cell(on, task.row, task.column, task.depth)
        else if (task.kind === 'pivot') {
          const members = this.#pivots.members(on, task.row, task.column)
          if (members === undefined || isRefusal(members))
            return refuse('changed_since', 'A pivot changed. Start the trace again')
          const column = members.columns[task.offset % members.columns.length]
          const key = members.rows[Math.floor(task.offset / members.columns.length)],
            row = key === undefined ? undefined : members.source.rows.positionOf(key)
          if (key === undefined || row === undefined || column === undefined)
            return refuse('changed_since', 'A source row changed. Start the trace again')
          if (task.offset + 1 < members.rows.length * members.columns.length)
            this.#pending.push({ ...task, offset: task.offset + 1 })
          this.#cell(members.source, row, column, task.depth + 1, placeOfRows(members.source.id, key))
        } else
          this.#range(
            {
              sheet: on,
              box: { fromRow: task.row, fromColumn: task.column, toRow: task.toRow, toColumn: task.toColumn },
            },
            task.depth,
          )
      }
    }
    while (this.#pending.at(-1)?.kind === 'end') {
      const task = this.#pending.pop()
      if (task?.kind === 'end') this.#way.delete(task.id)
    }
    const sources = this.#steps.slice(0, this.#most),
      ready = this.#steps.slice(this.#most)
    if (ready.length === 0 && this.#root >= roots && this.#pending.length === 0) return { sources, complete: true }
    return {
      sources,
      complete: false,
      stopped: sources.length === this.#most ? 'page_limit' : 'work_limit',
      next: JSON.stringify({
        root: this.#root,
        pending: this.#pending,
        done: [...this.#done],
        way: [...this.#way],
        ready,
      }),
    }
  }
  #tell(step: TraceStep): void {
    if (this.#isAsked(step)) this.#steps.push(step)
  }
  #cell(sheet: SheetReader, row: number, column: number, depth: number, pivotRow?: string): void {
    const place = cellName(sheet, row, column),
      rowKey = sheet.rows.keyAt(row),
      columnKey = sheet.columns.keyAt(column),
      cell = rowKey === undefined || columnKey === undefined ? undefined : sheet.cell(rowKey, columnKey),
      value = cell === undefined ? '' : shownText(this.#book, cell)
    const add = (its: Cited): void => {
      this.#tell({
        place,
        ...its,
        depth,
        ...(pivotRow === undefined ? {} : { pivotRow }),
        ...(value === '' ? {} : { value }),
      })
    }
    const id = cellAt(sheet, row, column) ?? place
    if (this.#way.has(id)) {
      add({ from: 'A circle: this number depends on itself', kind: 'calculated' })
      return
    }
    const cited = this.#cited.at(sheet, row, column)
    const members = this.#pivots.members(sheet, row, column)
    if (members !== undefined) {
      for (const c of cited) add(c)
      if (isRefusal(members)) {
        add({ from: members.message, kind: 'calculated' })
        return
      }
      const { info, rows } = members
      add({
        from: `Pivot · ${info.expression?.name ?? info.aggregate + ' of ' + (info.values ?? '')} · ${rows.length} source rows`,
        kind: 'calculated',
      })
      if (rows.length > 0) {
        this.#way.add(id)
        this.#pending.push({ kind: 'end', id }, { kind: 'pivot', sheet: sheet.id, row, column, depth, offset: 0 })
      }
      return
    }
    if (cell?.formula === undefined) {
      for (const c of cited) add(c)
      if (cited.length === 0) add(ending(cell, cellAt(sheet, row, column)))
      return
    }
    if (this.#done.has(id)) {
      add({ from: 'Shown above', kind: 'calculated' })
      return
    }
    this.#done.add(id)
    add({ from: `Calculated: ${formulaText(this.#book, { sheet, row, column }, cell) ?? ''}`, kind: 'calculated' })
    for (const c of [...cited, ...this.#outside(sheet, cell)]) this.#tell({ place, ...c, depth: depth + 1 })
    this.#way.add(id)
    this.#pending.push({ kind: 'end', id })
    for (const { sheet: input, box } of this.#inputs(sheet, cell, row, column).toReversed())
      this.#pending.push({
        kind: 'range',
        sheet: input.id,
        row: box.fromRow,
        column: box.fromColumn,
        toRow: box.toRow,
        toColumn: box.toColumn,
        depth: depth + 1,
      })
  }
  #outside(sheet: SheetReader, cell: Cell): readonly Cited[] {
    if (cell.formula === undefined) return []
    const inside = numbersIn(cell.formula),
      { outside } = this.#reads.of(cell.formula, sheet),
      { unsupported, unknownNames } = notCalculated(cell.formula, this.#book, sheet.id),
      text = cell.formula.parts.filter((p) => typeof p === 'string').join(' ')
    const books = outside
      ? this.#book.outside.filter((b) => b.name !== '' && text.includes(`[${b.number}]`)).map((b) => b.name)
      : []
    return [
      ...(inside.length === 0
        ? []
        : [{ from: `Numbers typed inside the formula: ${inside.join(', ')}`, kind: 'no_source' as const }]),
      ...(outside
        ? [{ from: `Another workbook that is not here${books.length === 0 ? '' : `: ${books.join(', ')}`}` }]
        : []),
      ...([...unsupported, ...unknownNames].length === 0
        ? []
        : [
            {
              from: `Worked out by Excel, with ${[...unsupported, ...unknownNames].join(', ')}. We do not know on which day`,
            },
          ]),
    ]
  }
  #inputs(sheet: SheetReader, cell: Cell, row: number, column: number): readonly Reach[] {
    const rowKey = sheet.rows.keyAt(row),
      columnKey = sheet.columns.keyAt(column)
    if (cell.formula === undefined || rowKey === undefined || columnKey === undefined) return []
    if (calculatorOf(this.#book) === undefined)
      return this.#reads.of(cell.formula, sheet).boxes.flatMap((box) => {
        const on = this.#book.sheet(box.sheet)
        return on === undefined ? [] : [{ sheet: on, box }]
      })
    return precedents(this.#book, sheet.id, rowKey, columnKey).flatMap(({ sheet: id, area }) => {
      const on = this.#book.sheet(id),
        box = on === undefined ? undefined : boxIn(on, area)
      return on === undefined || box === undefined ? [] : [{ sheet: on, box }]
    })
  }
  #range({ sheet, box }: Reach, depth: number): void {
    if (cellsIn(box) === 1) {
      this.#cell(sheet, box.fromRow, box.fromColumn, depth)
      return
    }
    const place = boxName({ sheet, box, whole: 'cells' }),
      worked: (readonly [number, number])[] = [],
      cited: (readonly [number, number])[] = []
    let typed = 0
    if (this.#done.has(place)) {
      this.#tell({ place, from: 'Shown above', kind: 'calculated', depth })
      return
    }
    this.#done.add(place)
    const last = Math.min(box.toRow, sheet.used.rows)
    for (let row = box.fromRow; row <= last; row++) {
      const key = sheet.rows.keyAt(row),
        line = key === undefined ? undefined : sheet.cellsIn(key)
      for (const [columnKey, cell] of line ?? []) {
        const column = sheet.columns.positionOf(columnKey)
        if (column === undefined || column < box.fromColumn || column > box.toColumn) continue
        if (cell.formula !== undefined || this.#pivots.members(sheet, row, column) !== undefined)
          worked.push([row, column])
        else if (typeof cell.typed === 'number') {
          if (this.#cited.at(sheet, row, column).length > 0) cited.push([row, column])
          else typed++
        }
      }
    }
    this.#tell({
      place,
      kind: typed === 0 ? 'calculated' : 'no_source',
      from: `A range with ${worked.length} formulas and ${typed + cited.length} typed numbers${typed === 0 ? '' : `, ${typed} of them without a source`}`,
      depth,
    })
    for (const [row, column] of [...cited, ...worked].reverse())
      this.#pending.push({ kind: 'cell', sheet: sheet.id, row, column, depth: depth + 1 })
  }
}
const citedIn = ({ margin: { links, sources } }: WorkbookReader): readonly (readonly [string, Cited])[] => [
  ...links.map((l) => [l.at, { from: fromLink, kind: 'linked', link: l.id }] as const),
  ...sources.map((s) => [s.at, { from: sourceInWords(s), kind: 'cited' }] as const),
]
const cellAt = (sheet: SheetReader, row: number, column: number): string | undefined => {
  const r = sheet.rows.keyAt(row),
    c = sheet.columns.keyAt(column)
  return r === undefined || c === undefined ? undefined : placeOfCell(sheet.id, r, c)
}
function ending(cell: Cell | undefined, at: string | undefined): Cited {
  const value = shownValue(cell)
  return cell?.spilledFrom !== undefined
    ? { from: 'Filled by a formula in another cell', kind: 'calculated' }
    : value === null
      ? { from: 'An empty cell' }
      : typeof value === 'number'
        ? { from: fromNowhere, kind: 'no_source', ...(at === undefined ? {} : { at }) }
        : { from: 'Text typed here or in the uploaded file' }
}
const mostShown = 50
function valueIn(book: WorkbookReader, { sheet, box }: Reach): string {
  const found: string[] = []
  for (let row = box.fromRow; row <= Math.min(box.toRow, sheet.used.rows) && found.length < mostShown; row++) {
    const key = sheet.rows.keyAt(row)
    for (const [columnKey, cell] of (key === undefined ? undefined : sheet.cellsIn(key)) ?? []) {
      const column = sheet.columns.positionOf(columnKey) ?? 0
      if (column >= box.fromColumn && column <= box.toColumn) found.push(shownText(book, cell))
    }
  }
  return namesInShort(found)
}
function placedOn(book: WorkbookReader, id: SheetReader['id'], row: number, column: number): { readonly at?: string } {
  const sheet = book.sheet(id),
    at = sheet === undefined ? undefined : cellAt(sheet, row, column)
  return at === undefined ? {} : { at }
}
function everyNumber(
  book: WorkbookReader,
  only: SourceKind | undefined,
  within: SheetReader | undefined,
): readonly TraceStep[] {
  const { links, sources } = book.margin,
    cited = [
      ...links.map((l) => ({ at: l.at, from: fromLink, kind: 'linked' as const, link: l.id })),
      ...sources.map((s) => ({ at: s.at, from: sourceInWords(s), kind: 'cited' as const })),
    ]
      .filter(isAskedFor(only))
      .flatMap(({ at, ...step }) => {
        const spot = spotIn(book, at),
          value = spot === undefined ? '' : valueIn(book, spot)
        return spot === undefined
          ? []
          : [
              {
                sheet: spot.sheet.id,
                row: spot.box.fromRow,
                column: spot.box.fromColumn,
                step: { place: boxName(spot), ...step, ...(value === '' ? {} : { value }) },
              },
            ]
      })
  const typed =
      only === undefined || only === 'no_source'
        ? withoutSource(book, within?.id).map(({ sheet, row, column, place, says, value }) => ({
            sheet,
            row,
            column,
            step: {
              place,
              ...placedOn(book, sheet, row, column),
              from: says,
              kind: 'no_source' as const,
              ...(value === undefined ? {} : { value }),
            },
          }))
        : [],
    order = new Map(book.sheets.map((s, i) => [s.id, i]))
  return asTheyStand(
    [...cited, ...typed].filter((s) => within === undefined || s.sheet === within.id),
    (s) => [order.get(s.sheet) ?? 0, s.row, s.column],
  ).map((s) => s.step)
}
export function traceOf(book: WorkbookReader, { place, after, limit, only }: TraceAsk): Page | Refusal {
  const from = after === undefined ? 0 : Number(after),
    end = from + limit,
    spot = place === undefined ? undefined : spotAt(book, place)
  if (place !== undefined && spot === undefined) return notThere(book, place)
  if (spot === undefined || spot.whole !== 'cells') {
    const all = everyNumber(book, only, spot?.sheet)
    return {
      sources: all.slice(from, end),
      complete: end >= all.length,
      ...(end < all.length ? { next: String(end), stopped: 'page_limit' } : {}),
    }
  }
  return new Tracing(book, limit, only).read(spot, after)
}
