import { namesInShort, type Refusal } from '@office/core'
import { placeOfCell } from '../model/place.ts'
import { asTheyStand, fromLink, fromNowhere, isAskedFor, sourceInWords, type SourceKind, type TraceStep } from '@office/draw'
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

export interface TraceAsk { readonly place: string | undefined; readonly after: string | undefined; readonly limit: number; readonly only?: SourceKind | undefined }
const deepest = 60, mostInRange = 2_000, mostEmpty = 10_000
interface Cited extends Pick<TraceStep, 'from' | 'kind' | 'link' | 'at'> { readonly shown?: string }
interface Reach { readonly sheet: SheetReader; readonly box: Box }

class Tracing {
  readonly #steps: TraceStep[] = []
  readonly #cited: CitedCells<Cited>
  readonly #book: WorkbookReader
  readonly #most: number
  readonly #done = new Set<string>()
  readonly #way = new Set<string>()
  readonly #reads: FormulaReads
  readonly #isAsked: (step: TraceStep) => boolean
  constructor(book: WorkbookReader, most: number, only: SourceKind | undefined) { this.#book = book; this.#most = most; this.#isAsked = isAskedFor(only); this.#reads = new FormulaReads(book); this.#cited = new CitedCells(book, citedIn(book)) }
  get steps(): readonly TraceStep[] { return this.#steps }
  get full(): boolean { return this.#steps.length >= this.#most }
  #tell(step: TraceStep): void { if (this.#isAsked(step)) this.#steps.push(step) }
  readonly cell = (sheet: SheetReader, row: number, column: number, depth: number): void => {
    if (this.full) return
    const place = cellName(sheet, row, column), rowKey = sheet.rows.keyAt(row), columnKey = sheet.columns.keyAt(column), cell = rowKey === undefined || columnKey === undefined ? undefined : sheet.cell(rowKey, columnKey), value = cell === undefined ? '' : shownText(this.#book, cell)
    const add = (its: Cited): void => { this.#tell({ place, ...its, depth, ...(value === '' ? {} : { value }) }) }
    if (this.#way.has(place)) { add({ from: 'A circle: this number depends on itself', kind: 'calculated' }); return }
    const cited = this.#cited.at(sheet, row, column)
    if (cell?.formula === undefined) { for (const c of cited) add(c); if (cited.length === 0) add(ending(cell, cellAt(sheet, row, column))); return }
    if (this.#done.has(place)) { add({ from: 'Shown above', kind: 'calculated' }); return }
    this.#done.add(place)
    add({ from: `Calculated: ${formulaText(this.#book, { sheet, row, column }, cell) ?? ''}`, kind: 'calculated' })
    for (const c of [...cited, ...this.#outside(sheet, cell)]) this.#tell({ place, ...c, depth: depth + 1 })
    this.#way.add(place)
    if (depth < deepest) for (const reach of this.#inputs(sheet, cell, row, column)) this.#range(reach, depth + 1)
    this.#way.delete(place)
  }
  #outside(sheet: SheetReader, cell: Cell): readonly Cited[] {
    if (cell.formula === undefined) return []
    const inside = numbersIn(cell.formula), { outside } = this.#reads.of(cell.formula, sheet), { unsupported, unknownNames } = notCalculated(cell.formula, this.#book, sheet.id), text = cell.formula.parts.filter((p) => typeof p === 'string').join(' ')
    const books = outside ? this.#book.outside.filter((b) => b.name !== '' && text.includes(`[${b.number}]`)).map((b) => b.name) : []
    return [
      ...(inside.length === 0 ? [] : [{ from: `Numbers typed inside the formula: ${inside.join(', ')}`, kind: 'no_source' as const }]), ...(outside ? [{ from: `Another workbook that is not here${books.length === 0 ? '' : `: ${books.join(', ')}`}` }] : []),
      ...([...unsupported, ...unknownNames].length === 0 ? [] : [{ from: `Worked out by Excel, with ${[...unsupported, ...unknownNames].join(', ')}. We do not know on which day` }]),
    ]
  }
  #inputs(sheet: SheetReader, cell: Cell, row: number, column: number): readonly Reach[] {
    const rowKey = sheet.rows.keyAt(row), columnKey = sheet.columns.keyAt(column)
    if (cell.formula === undefined || rowKey === undefined || columnKey === undefined) return []
    if (calculatorOf(this.#book) === undefined) return this.#reads.of(cell.formula, sheet).boxes.flatMap((box) => { const on = this.#book.sheet(box.sheet); return on === undefined ? [] : [{ sheet: on, box }] })
    return precedents(this.#book, sheet.id, rowKey, columnKey).flatMap(({ sheet: id, area }) => { const on = this.#book.sheet(id), box = on === undefined ? undefined : boxIn(on, area); return on === undefined || box === undefined ? [] : [{ sheet: on, box }] })
  }
  #range({ sheet, box }: Reach, depth: number): void {
    if (cellsIn(box) === 1) { this.cell(sheet, box.fromRow, box.fromColumn, depth); return }
    const place = boxName({ sheet, box, whole: 'cells' }), worked: (readonly [number, number])[] = [], cited: (readonly [number, number])[] = []
    let typed = 0
    if (this.full) return
    if (this.#done.has(place)) { this.#tell({ place, from: 'Shown above', kind: 'calculated', depth }); return }
    this.#done.add(place)
    const last = Math.min(box.toRow, sheet.used.rows)
    for (let row = box.fromRow; row <= last; row++) {
      const key = sheet.rows.keyAt(row), line = key === undefined ? undefined : sheet.cellsIn(key)
      for (const [columnKey, cell] of line ?? []) {
        const column = sheet.columns.positionOf(columnKey)
        if (column === undefined || column < box.fromColumn || column > box.toColumn) continue
        if (cell.formula !== undefined) worked.push([row, column])
        else if (typeof cell.typed === 'number') { if (this.#cited.at(sheet, row, column).length > 0) cited.push([row, column]); else typed++ }
      }
    }
    this.#tell({ place, kind: typed === 0 ? 'calculated' : 'no_source', from: `A range with ${worked.length} formulas and ${typed + cited.length} typed numbers${typed === 0 ? '' : `, ${typed} of them without a source`}`, depth })
    for (const [row, column] of [...cited, ...worked].slice(0, mostInRange)) this.cell(sheet, row, column, depth + 1)
  }
}
const citedIn = ({ margin: { links, sources } }: WorkbookReader): readonly (readonly [string, Cited])[] => [
  ...links.map((l) => [l.at, { from: fromLink, kind: 'linked', link: l.id }] as const),
  ...sources.map((s) => [s.at, { from: sourceInWords(s), kind: 'cited' }] as const),
]
const cellAt = (sheet: SheetReader, row: number, column: number): string | undefined => { const r = sheet.rows.keyAt(row), c = sheet.columns.keyAt(column); return r === undefined || c === undefined ? undefined : placeOfCell(sheet.id, r, c) }
function ending(cell: Cell | undefined, at: string | undefined): Cited {
  const value = shownValue(cell)
  return cell?.spilledFrom !== undefined ? { from: 'Filled by a formula in another cell', kind: 'calculated' } : value === null ? { from: 'An empty cell' } : typeof value === 'number' ? { from: fromNowhere, kind: 'no_source', ...(at === undefined ? {} : { at }) } : { from: 'Text typed here or in the uploaded file' }
}
const mostShown = 50
function valueIn(book: WorkbookReader, { sheet, box }: Reach): string {
  const found: string[] = []
  for (let row = box.fromRow; row <= Math.min(box.toRow, sheet.used.rows) && found.length < mostShown; row++) {
    const key = sheet.rows.keyAt(row)
    for (const [columnKey, cell] of (key === undefined ? undefined : sheet.cellsIn(key)) ?? []) { const column = sheet.columns.positionOf(columnKey) ?? 0; if (column >= box.fromColumn && column <= box.toColumn) found.push(shownText(book, cell)) }
  }
  return namesInShort(found)
}
function placedOn(book: WorkbookReader, id: SheetReader['id'], row: number, column: number): { readonly at?: string } { const sheet = book.sheet(id), at = sheet === undefined ? undefined : cellAt(sheet, row, column); return at === undefined ? {} : { at } }
function everyNumber(book: WorkbookReader, only: SourceKind | undefined, within: SheetReader | undefined): readonly TraceStep[] {
  const { links, sources } = book.margin, cited = [...links.map((l) => ({ at: l.at, from: fromLink, kind: 'linked' as const, link: l.id })), ...sources.map((s) => ({ at: s.at, from: sourceInWords(s), kind: 'cited' as const }))].filter(isAskedFor(only)).flatMap(({ at, ...step }) => {
    const spot = spotIn(book, at), value = spot === undefined ? '' : valueIn(book, spot)
    return spot === undefined ? [] : [{ sheet: spot.sheet.id, row: spot.box.fromRow, column: spot.box.fromColumn, step: { place: boxName(spot), ...step, ...(value === '' ? {} : { value }) } }]
  })
  const typed = only === undefined || only === 'no_source' ? withoutSource(book, within?.id).map(({ sheet, row, column, place, says, value }) => ({ sheet, row, column, step: { place, ...placedOn(book, sheet, row, column), from: says, kind: 'no_source' as const, ...(value === undefined ? {} : { value }) } })) : [], order = new Map(book.sheets.map((s, i) => [s.id, i]))
  return asTheyStand([...cited, ...typed].filter((s) => within === undefined || s.sheet === within.id), (s) => [order.get(s.sheet) ?? 0, s.row, s.column]).map((s) => s.step)
}
export function traceOf(book: WorkbookReader, { place, after, limit, only }: TraceAsk): { readonly sources: readonly TraceStep[]; readonly next?: string } | Refusal {
  const from = after === undefined ? 0 : Number(after), end = from + limit, spot = place === undefined ? undefined : spotAt(book, place)
  if (place !== undefined && spot === undefined) return notThere(book, place)
  if (spot === undefined || spot.whole !== 'cells') {
    const all = everyNumber(book, only, spot?.sheet)
    return { sources: all.slice(from, end), ...(end < all.length ? { next: String(end) } : {}) }
  }
  const tracing = new Tracing(book, end + 1, only), { sheet, box } = spot
  if (cellsIn(box) <= mostEmpty) { for (let row = box.fromRow; row <= box.toRow; row++) for (let column = box.fromColumn; column <= box.toColumn; column++) tracing.cell(sheet, row, column, 0) }
  else for (let row = box.fromRow; row <= Math.min(box.toRow, sheet.used.rows) && !tracing.full; row++) {
    const key = sheet.rows.keyAt(row), filled = [...(key === undefined ? [] : sheet.cellsIn(key) ?? [])].map(([column]) => sheet.columns.positionOf(column) ?? 0)
    for (const column of filled.filter((c) => c >= box.fromColumn && c <= box.toColumn).toSorted((a, b) => a - b)) tracing.cell(sheet, row, column, 0)
  }
  return { sources: tracing.steps.slice(from, end), ...(tracing.steps.length > end ? { next: String(end) } : {}) }
}
