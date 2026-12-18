import type { Refusal } from '@office/core'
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
import { boxName, cellName, notThere, spotAt } from './places.ts'

export interface TraceStep { readonly place: string; readonly from: string; readonly depth?: number; readonly value?: string; readonly link?: string }
export interface TraceAsk { readonly place: string | undefined; readonly after: string | undefined; readonly limit: number }
const deepest = 60, mostInRange = 2_000, mostEmpty = 10_000
interface Cited { readonly from: string; readonly link?: string }
interface Reach { readonly sheet: SheetReader; readonly box: Box }

class Tracing {
  readonly #steps: TraceStep[] = []
  readonly #cited = new Map<string, readonly Cited[]>()
  readonly #book: WorkbookReader
  readonly #most: number
  readonly #done = new Set<string>()
  readonly #way = new Set<string>()
  readonly #reads: FormulaReads
  constructor(book: WorkbookReader, most: number) { this.#book = book; this.#most = most; this.#reads = new FormulaReads(book); this.#cite() }
  get steps(): readonly TraceStep[] { return this.#steps }
  get full(): boolean { return this.#steps.length >= this.#most }
  readonly cell = (sheet: SheetReader, row: number, column: number, depth: number): void => {
    if (this.full) return
    const place = cellName(sheet, row, column), rowKey = sheet.rows.keyAt(row), columnKey = sheet.columns.keyAt(column), cell = rowKey === undefined || columnKey === undefined ? undefined : sheet.cell(rowKey, columnKey), value = cell === undefined ? '' : shownText(this.#book, cell)
    const add = (from: string, link?: string): void => { this.#steps.push({ place, from, depth, ...(value === '' ? {} : { value }), ...(link === undefined ? {} : { link }) }) }
    if (this.#way.has(place)) { add('A circle: this number depends on itself'); return }
    const cited = this.#cited.get(place) ?? []
    if (cell?.formula === undefined) { for (const c of cited) add(c.from, c.link); if (cited.length === 0) add(ending(cell)); return }
    if (this.#done.has(place)) { add('Shown above'); return }
    this.#done.add(place)
    add(`Calculated: ${formulaText(this.#book, { sheet, row, column }, cell) ?? ''}`)
    for (const c of [...cited, ...this.#outside(sheet, cell).map((from): Cited => ({ from }))]) this.#steps.push({ place, ...c, depth: depth + 1 })
    this.#way.add(place)
    if (depth < deepest) for (const reach of this.#inputs(sheet, cell, row, column)) this.#range(reach, depth + 1)
    this.#way.delete(place)
  }
  #cite(): void {
    const { links, sources } = this.#book.margin, add = (anchor: (typeof links)[number]['at'], said: Cited): void => { const at = this.#book.addressOf(anchor); if (at !== undefined) this.#cited.set(at, [...this.#cited.get(at) ?? [], said]) }
    for (const l of links) add(l.at, { from: 'Linked from another file', link: l.id })
    for (const s of sources) add(s.at, { from: ['A source', s.web, s.upload, s.page === undefined ? undefined : `page ${s.page}`, s.quote === undefined ? undefined : `"${s.quote}"`, s.note].filter((x) => x !== undefined).join(', ') })
  }
  #outside(sheet: SheetReader, cell: Cell): readonly string[] {
    if (cell.formula === undefined) return []
    const inside = numbersIn(cell.formula), { outside } = this.#reads.of(cell.formula, sheet), { unsupported, unknownNames } = notCalculated(cell.formula, this.#book), text = cell.formula.parts.filter((p) => typeof p === 'string').join(' ')
    const books = outside ? this.#book.outside.filter((b) => text.includes(`[${b.number}]`)).map((b) => b.name) : []
    return [
      ...(inside.length === 0 ? [] : [`Numbers typed inside the formula: ${inside.join(', ')}`]), ...(outside ? [`Another workbook that is not here${books.length === 0 ? '' : `: ${books.join(', ')}`}`] : []),
      ...([...unsupported, ...unknownNames].length === 0 ? [] : [`Worked out by Excel, with ${[...unsupported, ...unknownNames].join(', ')}. We do not know on which day`]),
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
    if (this.#done.has(place)) { this.#steps.push({ place, from: 'Shown above', depth }); return }
    this.#done.add(place)
    const last = Math.min(box.toRow, sheet.used.rows)
    for (let row = box.fromRow; row <= last; row++) {
      const key = sheet.rows.keyAt(row), line = key === undefined ? undefined : sheet.cellsIn(key)
      for (const [columnKey, cell] of line ?? []) {
        const column = sheet.columns.positionOf(columnKey)
        if (column === undefined || column < box.fromColumn || column > box.toColumn) continue
        if (cell.formula !== undefined) worked.push([row, column])
        else if (typeof cell.typed === 'number') { if (this.#cited.has(cellName(sheet, row, column))) cited.push([row, column]); else typed++ }
      }
    }
    this.#steps.push({ place, from: `A range with ${worked.length} formulas and ${typed + cited.length} typed numbers${typed === 0 ? '' : `, ${typed} of them without a source`}`, depth })
    for (const [row, column] of [...cited, ...worked].slice(0, mostInRange)) this.cell(sheet, row, column, depth + 1)
  }
}
function ending(cell: Cell | undefined): string {
  const value = shownValue(cell)
  return cell?.spilledFrom !== undefined ? 'Filled by a formula in another cell' : value === null ? 'An empty cell' : typeof value === 'number' ? 'A number typed here or in the uploaded file, without a source' : 'Text typed here or in the uploaded file'
}
export function traceOf(book: WorkbookReader, { place, after, limit }: TraceAsk): { readonly sources: readonly TraceStep[]; readonly next?: string } | Refusal {
  const from = after === undefined ? 0 : Number(after), end = from + limit, spot = place === undefined ? undefined : spotAt(book, place)
  if (place !== undefined && spot === undefined) return notThere(book, place)
  if (spot === undefined || spot.whole !== 'cells') {
    const all = withoutSource(book, spot?.sheet.id).map((c): TraceStep => ({ place: c.place, from: c.says, ...(c.value === undefined ? {} : { value: c.value }) }))
    return { sources: all.slice(from, end), ...(end < all.length ? { next: String(end) } : {}) }
  }
  const tracing = new Tracing(book, end + 1), { sheet, box } = spot
  if (cellsIn(box) <= mostEmpty) { for (let row = box.fromRow; row <= box.toRow; row++) for (let column = box.fromColumn; column <= box.toColumn; column++) tracing.cell(sheet, row, column, 0) }
  else for (let row = box.fromRow; row <= Math.min(box.toRow, sheet.used.rows) && !tracing.full; row++) {
    const key = sheet.rows.keyAt(row), filled = [...(key === undefined ? [] : sheet.cellsIn(key) ?? [])].map(([column]) => sheet.columns.positionOf(column) ?? 0)
    for (const column of filled.filter((c) => c >= box.fromColumn && c <= box.toColumn).toSorted((a, b) => a - b)) tracing.cell(sheet, row, column, 0)
  }
  return { sources: tracing.steps.slice(from, end), ...(tracing.steps.length > end ? { next: String(end) } : {}) }
}
