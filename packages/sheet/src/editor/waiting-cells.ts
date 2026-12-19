import type { RawEdit } from '@office/core'
import type { Lifetime, Stop } from '@office/draw/editor'
import type { SpotKeys } from './states/choosing.ts'
import { readSpot } from '../model/address.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { atOnce, slowly, type Slow } from './slowly.ts'
import { Uses, numberOfCell, type Reader, type Scan } from './waiting-marks.ts'
import { largest } from '../model/extremes.ts'

type Cells = ReadonlyMap<SheetId, ReadonlySet<number>>
interface Own { readonly cells: Cells; readonly sought?: true }
interface Changed { readonly sheet: SheetId; readonly cell: number }
interface Work { readonly kind: 'follow' | 'scan' | 'users'; readonly go: () => Slow<void> }
const nothing = { unsure: 0, formulas: 0 } as const
const order = { follow: 0, scan: 1, users: 2 } as const
const mostCells = 20_000
const changesValues: ReadonlySet<string> = new Set(['setCells', 'clearCells', 'copyCells', 'moveCells', 'fillCells', 'insertCells', 'deleteCells', 'deleteRows', 'deleteColumns', 'sort', 'putBack', 'goalSeek', 'setReferences'])

export function changedBy(book: WorkbookReader, edits: readonly RawEdit[]): readonly Changed[] {
  const changed: Changed[] = []
  for (const edit of edits) {
    if (!changesValues.has(edit.edit)) continue
    const width = Array.isArray(edit['values']) ? largest(edit['values'].map((row: unknown) => (Array.isArray(row) ? row.length : 1)), 1) : 1, height = Array.isArray(edit['values']) ? edit['values'].length : 1
    for (const name of ['at', 'range', 'to', 'rows', 'columns', 'cells'] as const) {
      const said = edit[name], spot = typeof said === 'string' ? readSpot(said) : undefined, sheet = spot?.sheet === undefined ? undefined : book.sheetNamed(spot.sheet)
      if (spot?.box === undefined || sheet === undefined) continue
      const { used } = sheet, { box } = spot, toRow = Math.min(name === 'at' ? box.fromRow + height - 1 : box.toRow, Math.max(used.rows, box.fromRow)), toColumn = Math.min(name === 'at' ? box.fromColumn + width - 1 : box.toColumn, Math.max(used.columns, box.fromColumn))
      for (let r = box.fromRow; r <= toRow; r++) for (let c = box.fromColumn; c <= toColumn && changed.length < mostCells; c++) {
        const row = sheet.rows.keyAt(r), column = sheet.columns.keyAt(c)
        if (row !== undefined && column !== undefined) changed.push({ sheet: sheet.id, cell: numberOfCell(row, column) })
      }
    }
  }
  return changed
}
export class WaitingCells {
  readonly #uses = new Uses()
  readonly #tell: () => void
  #lifetime: Lifetime | undefined
  #book: WorkbookReader | undefined
  #own: readonly Own[] = []
  #work: readonly Work[] = []
  #stop: Stop | undefined
  #scan: Scan | undefined
  constructor(tell: () => void) { this.#tell = tell }
  get formulas(): Scan { return this.#scan ?? nothing }
  get count(): number { let n = 0; for (const { cells } of this.#own) for (const set of cells.values()) n += set.size; return n }
  readonly isWaiting = (sheet: SheetId, row: RowKey, column: ColumnKey): boolean => this.#own.some(({ cells }) => cells.get(sheet)?.has(numberOfCell(row, column)) === true)
  readonly mayWait = (sheet: SheetId, row: RowKey, column: ColumnKey): boolean => this.#own.some((own) => own.sought === true) || this.isWaiting(sheet, row, column)
  readonly follow = (changed: readonly Reader[], done: (users: Cells) => void): void => {
    const uses = this.#uses, bookNow = (): WorkbookReader | undefined => this.#book
    this.#add({ kind: 'users', *go() { const book = bookNow(); if (book !== undefined) done(yield* uses.after(book, changed)) } })
  }
  readonly findUsers = (book: WorkbookReader, sheet: SheetId, { row, column }: SpotKeys, done: (users: readonly Reader[]) => void): void => {
    const uses = this.#uses
    this.#add({ kind: 'users', *go() { done(row === undefined || column === undefined ? [] : yield* uses.direct(book, { sheet, cell: numberOfCell(row, column) })) } })
  }
  readonly begin = (lifetime: Lifetime, book: WorkbookReader): void => {
    this.#lifetime = lifetime
    this.#book = book
    this.#work = []
    this.#stop = undefined
    this.#scanLater()
  }
  readonly changed = (book: WorkbookReader, waiting: number): void => {
    this.#book = book
    this.settled(waiting)
    this.#scanLater()
  }
  readonly settled = (waiting: number): void => {
    if (this.#own.length <= waiting) return
    this.#own = waiting === 0 ? [] : this.#own.slice(-waiting)
    this.#tell()
  }
  readonly before = (book: WorkbookReader, edits: readonly RawEdit[]): Cells | undefined => (edits.some((e) => e.edit.startsWith('delete') || e.edit === 'sort' || e.edit === 'moveCells') ? atOnce(this.#afterChange(book, edits)) : undefined)
  readonly #afterChange = function* (this: WaitingCells, book: WorkbookReader, edits: readonly RawEdit[]): Slow<Cells> {
    if (this.#scan === undefined) yield* this.#uses.scan(book)
    return yield* this.#uses.after(book, changedBy(book, edits))
  }
  readonly made = (book: WorkbookReader, edits: readonly RawEdit[], before: Cells | undefined): void => {
    if (before !== undefined) { this.#own = [...this.#own, { cells: before }]; this.#tell(); return }
    const empty: Own = { cells: new Map(), sought: true }, changed = changedBy(book, edits), { book: known = book, uses, replace } = { book: this.#book, uses: this.#uses, replace: this.#replace }
    this.#own = [...this.#own, empty]
    this.#add({ kind: 'follow', *go() { replace(empty, yield* uses.after(known, changed)) } })
  }
  readonly #replace = (old: Own, cells: Cells): void => {
    if (!this.#own.includes(old)) return
    this.#own = this.#own.map((own) => (own === old ? { cells } : own))
    if (cells.size > 0) this.#tell()
  }
  #scanLater(): void {
    const { uses, settle } = { uses: this.#uses, settle: (scan: Scan): void => { const changed = scan.unsure !== this.formulas.unsure; this.#scan = scan; if (changed) this.#tell() } }, book = this.#book
    if (book === undefined || this.#work.some((w) => w.kind === 'scan')) return
    this.#add({ kind: 'scan', *go() { settle(yield* uses.scan(book)) } })
  }
  #add(work: Work): void {
    this.#work = [...this.#work, work].sort((a, b) => order[a.kind] - order[b.kind])
    if (this.#stop === undefined) this.#next()
  }
  #next(): void {
    const [first, ...rest] = this.#work
    this.#work = rest
    this.#stop = first === undefined || this.#lifetime === undefined ? undefined : slowly(this.#lifetime, first.go(), () => { this.#next() })
  }
}
