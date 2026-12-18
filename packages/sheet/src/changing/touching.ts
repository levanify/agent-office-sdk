import { placeFrom, some, type NonEmpty, type Place, type Touch, type What } from '@office/core'
import type { Box } from '../model/address.ts'
import { areaIn, boxIn, compact, crosses } from '../model/boxes.ts'
import { loadFormula } from '../calculator/formula-text.ts'
import { shownValue, type Cell, type Formula, type Reference, type Scalar } from '../model/cell.ts'
import { mostColumns, type ColumnKey, type RowKey, type SheetId } from '../model/ids.ts'
import { blockAt, coveredBy, layoutIn, reach, unit, type SheetLayout } from '../model/meaning.ts'
import { placeOfArea, placeOfCell, placeOfNumbers } from '../model/place.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { addedUp, referencesOf, totalsOver } from './totals.ts'
import type { Content } from './step.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import type { Looks } from './paste.ts'

export interface Coming { readonly row: RowKey; readonly column: ColumnKey; readonly typed: Scalar; readonly formula: Formula | undefined }
export const coming = (row: RowKey, column: ColumnKey, content: Content | undefined): Coming => ({ row, column, typed: content?.typed ?? null, formula: content?.formula === undefined ? undefined : loadFormula(content.formula) })
const counts = (cell: Pick<Cell, 'typed' | 'formula'> | undefined): boolean => cell !== undefined && (cell.formula !== undefined || typeof cell.typed === 'number')

export class Touches {
  readonly #book: WorkbookReader
  readonly #found: Touch[] = []
  constructor(book: WorkbookReader) { this.#book = book }
  readonly writes = (place: Place, what: What): void => { this.#found.push({ writes: place, what }) }
  readonly uses = (place: Place, what: What): void => { this.#found.push({ uses: place, what }) }
  readonly joins = (place: Place): void => { this.#found.push({ joins: place }) }
  readonly opens = (above: Place | 'start', below: Place | 'end'): void => { this.#found.push({ opens: [above, below] }) }
  readonly boxes = (sheet: SheetReader, boxes: readonly Box[], way: 'writes' | 'uses', what: What): void => {
    for (const box of compact(boxes)) {
      const area = areaIn(sheet, box)
      if (area !== undefined) this[way](placeOfArea(sheet.id, area), what)
    }
  }
  done(otherwise: Touch): NonEmpty<Touch> {
    const seen = new Map(this.#found.map((t) => [JSON.stringify(t), t]))
    return some([...seen.values()]) ?? [otherwise]
  }

  readonly contents = (id: SheetId, list: readonly Coming[]): void => {
    const sheet = this.#book.sheet(id)
    if (sheet === undefined) return
    const at = list.flatMap((c) => { const row = sheet.rows.positionOf(c.row), column = sheet.columns.positionOf(c.column); return row === undefined || column === undefined ? [] : [{ ...c, at: { fromRow: row, toRow: row, fromColumn: column, toColumn: column }, was: sheet.cell(c.row, c.column) }] })
    this.boxes(sheet, at.map((c) => c.at), 'writes', 'content')
    this.boxes(sheet, at.filter(counts).map((c) => c.at), 'uses', 'meaning')
    this.#comeOrGo(sheet, at.filter((c) => counts(c) !== counts(c.was)).map((c) => c.at))
    this.formulas(id, at.flatMap((c) => (c.formula === undefined ? [] : [c.formula])))
    this.#added(id, at.flatMap((c) => [c.formula, c.was?.formula].filter((f) => f !== undefined)))
    this.#words(sheet, at.filter((c) => isWord(c.typed) || c.was !== undefined && isWord(shownValue(c.was))).map((c) => ({ row: c.at.fromRow, column: c.at.fromColumn, words: [c.typed, c.was === undefined ? null : shownValue(c.was)] })))
  }
  readonly looks = (sheet: SheetReader, looks: Looks | undefined): void => {
    if (looks === undefined) return
    const boxes: Box[] = [], numbers: Box[] = []
    for (const { row, column, style } of looks.cells) {
      const r = sheet.rows.positionOf(row), c = sheet.columns.positionOf(column), was = this.#book.style(sheet.cell(row, column)?.style ?? inheritedStyle(sheet, row, column)).numberFormat
      if (r === undefined || c === undefined) continue
      const box = { fromRow: r, toRow: r, fromColumn: c, toColumn: c }
      boxes.push(box)
      if (looks.styles[style]?.numberFormat !== was) numbers.push(box)
    }
    this.boxes(sheet, boxes, 'writes', 'format')
    this.boxes(sheet, numbers, 'writes', 'meaning')
  }
  readonly #comeOrGo = (sheet: SheetReader, boxes: readonly Box[]): void => {
    const list = compact(boxes)
    for (const total of totalsOver(this.#book, sheet, list)) this.joins(placeOfCell(total.sheet, total.row, total.column))
    for (const box of list) { const area = areaIn(sheet, box); if (area !== undefined) this.writes(placeOfNumbers(sheet.id, area), 'meaning') }
  }
  readonly #added = (home: SheetId, formulas: readonly Formula[]): void => {
    for (const { sheet, boxes } of this.#boxesOf(formulas.flatMap((formula) => addedUp(this.#book, formula, home)))) {
      this.boxes(sheet, boxes, 'uses', 'existence')
      for (const box of compact(boxes)) { const area = areaIn(sheet, box); if (area !== undefined) this.uses(placeOfNumbers(sheet.id, area), 'meaning') }
    }
  }
  readonly #boxesOf = (references: readonly (Reference & { readonly on: SheetId })[]): readonly { readonly sheet: SheetReader; readonly boxes: readonly Box[] }[] => {
    const found = new Map<SheetId, Box[]>()
    for (const { on, area } of references) {
      const sheet = this.#book.sheet(on), box = sheet === undefined ? undefined : boxIn(sheet, area), list = found.get(on)
      if (box !== undefined) { if (list === undefined) found.set(on, [box]); else list.push(box) }
    }
    return [...found].flatMap(([on, boxes]) => { const sheet = this.#book.sheet(on); return sheet === undefined ? [] : [{ sheet, boxes }] })
  }
  readonly formulas = (home: SheetId, formulas: readonly Formula[]): void => {
    const reads = formulas.flatMap((formula) => referencesOf(this.#book, formula, home))
    for (const { on, area, shape } of reads) { const sheet = this.#book.sheet(on); if (sheet === undefined || boxIn(sheet, area) === undefined) this.uses(placeOfArea(on, area, shape === 'rows' || shape === 'columns' ? shape : 'cells'), 'existence') }
    for (const { sheet, boxes } of this.#boxesOf(reads)) {
      this.boxes(sheet, boxes, 'uses', 'existence')
      this.boxes(sheet, boxes, 'uses', 'meaning')
    }
  }
  readonly #words = (sheet: SheetReader, list: readonly { readonly row: number; readonly column: number; readonly words: readonly Scalar[] }[]): void => {
    if (list.length === 0) return
    const layout = layoutIn(this.#book, sheet), boxes: Box[] = []
    for (const { row, column, words } of list) boxes.push(...meaningOf(layout, row, column, words))
    this.boxes(sheet, boxes, 'writes', 'meaning')
  }
  readonly linesGone = (id: SheetId, doomed: readonly Box[], way: 'rows' | 'columns'): void => {
    const sheet = this.#book.sheet(id)
    if (sheet === undefined) return
    const numbers: Box[] = [], formulas: Formula[] = [], words: { readonly row: number; readonly column: number; readonly words: readonly Scalar[] }[] = []
    for (const [key, line] of sheet.filledRows) for (const [column, cell] of line) {
      const row = sheet.rows.positionOf(key), at = sheet.columns.positionOf(column)
      if (row === undefined || at === undefined || !doomed.some((box) => row >= box.fromRow && row <= box.toRow && at >= box.fromColumn && at <= box.toColumn)) continue
      if (cell.formula !== undefined) formulas.push(cell.formula)
      if (counts(cell)) numbers.push({ fromRow: row, toRow: row, fromColumn: at, toColumn: at })
      if (isWord(shownValue(cell))) words.push({ row, column: at, words: [shownValue(cell)] })
    }
    for (const box of compact(doomed)) { const area = areaIn(sheet, box); if (area !== undefined) this.writes(placeOfArea(id, area, way), 'existence') }
    this.#comeOrGo(sheet, numbers)
    this.#added(id, formulas)
    this.#words(sheet, words)
  }
}
const isWord = (value: Scalar): boolean => typeof value === 'string' || typeof value === 'number' && Number.isInteger(value) && value >= 1900 && value <= 2100
function meaningOf(layout: SheetLayout, row: number, column: number, words: readonly Scalar[]): readonly Box[] {
  const found: Box[] = [], block = blockAt(layout, row)
  if (words.some((w) => typeof w === 'string' && unit.test(w))) { const { from, to } = coveredBy(layout, row); found.push({ fromRow: from, toRow: to, fromColumn: 1, toColumn: mostColumns }) }
  if (block !== undefined && row <= block.headings) found.push({ fromRow: block.top, toRow: reach(block), fromColumn: column, toColumn: column })
  else if (words.some((w) => typeof w === 'string')) found.push({ fromRow: row, toRow: row, fromColumn: 1, toColumn: mostColumns })
  return found.filter((box) => !found.some((other) => other !== box && crosses(other, box) && other.fromRow <= box.fromRow && other.toRow >= box.toRow && other.fromColumn <= box.fromColumn && other.toColumn >= box.toColumn))
}
export function closing(book: WorkbookReader, sheet: SheetId, boxes: readonly Box[], way: 'rows' | 'columns'): NonEmpty<Touch> {
  const touches = new Touches(book)
  touches.linesGone(sheet, boxes, way)
  return touches.done({ writes: placeFrom(sheet), what: 'existence' })
}
