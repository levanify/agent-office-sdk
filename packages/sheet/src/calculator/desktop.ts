import type { Cell, ErrorValue, Scalar } from '../model/cell.ts'
import { columnLetters, readSpot } from '../model/address.ts'
import { mostColumns, mostRows } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { CellFacts } from '../values/desk.ts'
import type { LineIndex } from '../values/line-index.ts'
import { Block, Lambda, LeftOut, Range, Several, failed, failures, type Value } from '../values/value.ts'
import type { CellNode } from './cell-node.ts'
import type { Cells } from './cells.ts'
import type { Workplace } from './compile.ts'
import type { Evaluation } from './evaluation.ts'
import { factsOf } from './facts.ts'
import type { SheetWords } from './formula-tokens.ts'
import { Names } from './names.ts'
import { Patterns, Programs } from './programs.ts'
import { drawn } from './random.ts'
import { isFree, roomFor } from './room.ts'
import { roundedAsShown } from './shown-digits.ts'
import { tableBox } from './table-box.ts'
import { tableIn, type TableWords } from './table-words.ts'
import type { Moment } from './today.ts'

const deepestLambda = 160, mostCells = 4_000_000
export class Desktop implements Workplace {
  readonly #book: WorkbookReader
  readonly #evaluation: Evaluation
  readonly #patterns = new Patterns()
  readonly #daily = new Set<CellNode>()
  readonly #drawing = new Set<CellNode>()
  readonly #minding = new Set<CellNode>()
  readonly #naming = new Set<CellNode>()
  #cells: Cells
  #programs: Programs
  #names: Names
  #moment: Moment | undefined
  #lambdas = 0
  #draws = 0
  #drawer: CellNode | undefined
  constructor(book: WorkbookReader, evaluation: Evaluation, cells: Cells) {
    this.#book = book
    this.#evaluation = evaluation
    this.#cells = cells
    this.#programs = new Programs(cells, this, this.#patterns)
    this.#names = new Names(book, cells, this.#programs)
  }
  readonly sitWith = (cells: Cells): Programs => {
    this.#cells = cells
    this.#programs = new Programs(cells, this, this.#patterns)
    this.#names = new Names(this.#book, cells, this.#programs)
    this.#daily.clear()
    this.#drawing.clear()
    this.#minding.clear()
    this.#naming.clear()
    return this.#programs
  }
  get programs(): Programs { return this.#programs }
  get daily(): ReadonlySet<CellNode> { return this.#daily }
  get drawing(): ReadonlySet<CellNode> { return this.#drawing }
  get mindingRows(): ReadonlySet<CellNode> { return this.#minding }
  get usingNames(): ReadonlySet<CellNode> { return new Set([...this.#naming, ...this.#minding]) }
  readonly readNamesAgain = (): void => { this.#names = new Names(this.#book, this.#cells, this.#programs) }
  get moment(): Moment | undefined { return this.#moment }
  set moment(next: Moment | undefined) { this.#moment = next }
  #here(): CellNode {
    const { current } = this.#evaluation
    if (current === undefined) throw new Error('No cell is being worked out')
    return current
  }
  get sheet(): number { return this.#here().at.sheet }
  get row(): number { return this.#here().at.row }
  get column(): number { return this.#here().at.column }
  get date1904(): boolean { return this.#book.calculation.date1904 }
  get textIsZero(): boolean { return this.#cells.sheet(this.sheet)?.parts.oldFormulaRules === true }
  get sheetCount(): number { return this.#cells.count }
  get today(): number { return Math.floor(this.now) }
  get now(): number {
    this.#daily.add(this.#here())
    if (this.#moment === undefined) throw this.#evaluation.noDay
    return this.#moment.serial
  }
  readonly random = (): number => {
    const here = this.#here()
    this.#drawing.add(here)
    if (this.#evaluation.keepsDraw(here)) throw this.#evaluation.noDraw
    if (this.#drawer !== here) { this.#drawer = here; this.#draws = 0 }
    return drawn(this.#book.calculation.random, here.name, this.#draws++)
  }
  readonly forgetCell = (node: CellNode): void => { this.#daily.delete(node); this.#drawing.delete(node); this.#minding.delete(node); this.#naming.delete(node) }
  readonly startCell = (): void => { this.#drawer = undefined }
  readonly read = (range: Range, down: number, right: number): Scalar => {
    const node = range.cell > 0 ? this.#cells.node(range.cell) : this.#cells.at(range.sheet, range.fromRow + down, range.fromColumn + right)
    return node === undefined ? null : this.#evaluation.read(node)
  }
  readonly visit = (range: Range, take: (value: Scalar, down: number, right: number) => boolean | undefined): void => {
    const grid = this.#cells.grid(range.sheet)
    if (grid === undefined) return
    if (range.single) { take(this.read(range, 0, 0), 0, 0); return }
    const rows = grid.filledRows
    for (let i = grid.firstFrom(range.fromRow); i < rows.length; i++) {
      const row = rows[i] ?? 0
      if (row > range.toRow) return
      const line = grid.row(row)
      if (line === undefined) continue
      for (let c = range.fromColumn, last = Math.min(range.toColumn, line.length - 1); c <= last; c++) {
        const id = line[c] ?? 0, node = id === 0 ? undefined : this.#cells.node(id)
        if (node !== undefined && take(this.#evaluation.read(node), row - range.fromRow, c - range.fromColumn) === false) return
      }
    }
  }
  readonly indexed = (line: Range): LineIndex | undefined => this.#cells.indexed(line, this.date1904)
  readonly extent = (range: Range): { readonly rows: number; readonly columns: number } => {
    if (range.single) return { rows: 1, columns: 1 }
    const grid = this.#cells.grid(range.sheet)
    return { rows: Math.max(0, Math.min(range.rows, (grid?.height ?? 0) - range.fromRow + 1)), columns: Math.max(0, Math.min(range.columns, (grid?.width ?? 0) - range.fromColumn + 1)) }
  }
  readonly range = (sheet: number, fromRow: number, fromColumn: number, toRow: number, toColumn: number): Range | ErrorValue => {
    if (fromRow < 1 || fromColumn < 1 || toRow > mostRows || toColumn > mostColumns || sheet < 0 || sheet >= this.#cells.count) return failures.reference
    return this.#noted(new Range(sheet, fromRow, fromColumn, toRow, toColumn))
  }
  #noted(range: Range): Range {
    const { current } = this.#evaluation, watched = this.#cells.watched(range.sheet)
    if (current !== undefined && watched !== undefined) current.watch(watched.watch(range))
    return range
  }
  readonly one = (value: Value): Scalar => {
    if (typeof value !== 'object' || value === null) return value
    if (value instanceof Range) {
      if (value.single) return this.read(value, 0, 0)
      const { at } = this.#here()
      if (value.columns === 1 && at.row >= value.fromRow && at.row <= value.toRow) return this.read(value, at.row - value.fromRow, 0)
      if (value.rows === 1 && at.column >= value.fromColumn && at.column <= value.toColumn) return this.read(value, 0, at.column - value.fromColumn)
      return failures.value
    }
    if (value instanceof Block) return value.at(0, 0)
    if (value instanceof LeftOut) return null
    return value instanceof Several ? failures.value : value instanceof Lambda ? failures.calculation : value
  }
  readonly block = (value: Value): Block => {
    if (value instanceof Block) return value
    if (!(value instanceof Range)) return new Block(1, 1, [this.one(value)])
    if (value.single) return new Block(1, 1, [this.read(value, 0, 0)])
    return this.#cells.block(value, () => this.#blockOf(value))
  }
  #blockOf(value: Range): Block {
    const { rows, columns } = this.extent(value)
    if (rows * columns > mostCells) return this.onlyExcelKnows()
    const values: Scalar[] = Array.from({ length: rows * columns }, () => null)
    this.visit(value, (v, down, right) => { values[down * columns + right] = v; return undefined })
    return new Block(value.rows, value.columns, values, { rows, columns, rest: null })
  }
  readonly onlyExcelKnows = (): never => { throw this.#evaluation.onlyExcel }
  readonly deeper = (run: () => Value): Value => {
    if (this.#lambdas >= deepestLambda) return this.onlyExcelKnows()
    this.#lambdas++
    try { return run() } finally { this.#lambdas-- }
  }
  readonly named = (name: string, words: SheetWords | undefined): Value | undefined => {
    this.#naming.add(this.#here())
    if (words?.book !== undefined) return this.onlyExcelKnows()
    const on = words === undefined ? this.sheet : this.#cells.numberNamed(words.first), found = this.#names.find(name, on)
    if (found === undefined) return undefined
    const { pattern } = found
    if (pattern === undefined) return this.onlyExcelKnows()
    const { at } = this.#here(), references = found.moves ? found.references.map((r) => this.#programs.reference(r, at.sheet, { down: at.row - 1, right: at.column - 1 })) : found.still
    for (const value of references) for (const range of value instanceof Range ? [value] : value instanceof Several ? value.ranges : []) this.#noted(range)
    return this.deeper(() => pattern.run({ references, words: undefined }))
  }
  readonly tableNamed = (name: string, words: TableWords): Value => {
    this.#naming.add(this.#here())
    const { at } = this.#here(), found = this.#names.table(name, at)
    if (found === undefined) return failures.reference
    const box = tableBox(found.on, found.table, words, found.sheet === at.sheet ? at.row : undefined)
    return 'error' in box ? box : this.range(found.sheet, box.fromRow, box.fromColumn, box.toRow, box.toColumn)
  }
  readonly spotNamed = (text: string, words: SheetWords | undefined): Value => {
    this.#naming.add(this.#here())
    if (words?.book !== undefined) return this.onlyExcelKnows()
    const box = readSpot(text)?.box, from = words === undefined ? this.sheet : this.#cells.numberNamed(words.first), last = words?.last === undefined ? from : this.#cells.numberNamed(words.last)
    if (box === undefined || from === undefined || last === undefined) return failures.reference
    const ranges = Array.from({ length: Math.abs(last - from) + 1 }, (_, i) => this.range(Math.min(from, last) + i, box.fromRow, box.fromColumn, box.toRow, box.toColumn)).filter((r) => r instanceof Range), [only] = ranges
    return only === undefined ? failures.reference : ranges.length === 1 ? only : new Several(ranges)
  }
  readonly rangeNamed = (address: string, style: 'A1' | 'R1C1'): Value => {
    this.#naming.add(this.#here())
    const { at } = this.#here(), text = address.trim()
    if (text.includes('[') && text.includes(']') && text.includes('!')) return this.onlyExcelKnows()
    if (style === 'A1' && text.length > 1 && text.endsWith('#')) return this.spilledFrom(this.rangeNamed(text.slice(0, -1), style))
    const table = style === 'A1' ? tableIn(text) : undefined
    if (table !== undefined && this.#names.table(table.name, at) !== undefined) return table.words.rows.includes('this row') ? this.onlyExcelKnows() : this.tableNamed(table.name, table.words)
    const spot = readSpot(style === 'R1C1' ? this.#fromNumbers(text, at) ?? '' : text), on = spot?.sheet === undefined ? at.sheet : this.#cells.numberNamed(spot.sheet)
    if (spot?.box !== undefined) return on === undefined ? failures.reference : this.range(on, spot.box.fromRow, spot.box.fromColumn, spot.box.toRow, spot.box.toColumn)
    const cut = text.lastIndexOf('!'), sheet = cut < 0 ? undefined : text.slice(0, cut).replace(/^'|'$/g, '').replaceAll("''", "'")
    const value = this.named(text.slice(cut + 1), sheet === undefined ? undefined : { book: undefined, first: sheet, last: undefined })
    return value instanceof Range || value instanceof Several || value !== undefined && failed(value) ? value : failures.reference
  }
  #fromNumbers(text: string, at: CellNode['at']): string | undefined {
    const cut = text.lastIndexOf('!'), parts = text.slice(cut + 1).split(':').map((part) => /^(?=[RC])(R(?:\[(-?\d+)\]|(\d+))?)?(C(?:\[(-?\d+)\]|(\d+))?)?$/i.exec(part))
    const place = (said: string | undefined, move: string | undefined, fixed: string | undefined, own: number): number | undefined => said === undefined ? undefined : fixed !== undefined ? Number(fixed) : own + Number(move ?? 0)
    const written = parts.map((m) => m === null ? undefined : { row: place(m[1], m[2], m[3], at.row), column: place(m[4], m[5], m[6], at.column) }), [first] = written
    if (first === undefined || written.some((w) => w === undefined || (w.row ?? 1) < 1 || (w.column ?? 1) < 1 || (w.column ?? 1) > mostColumns || (w.row === undefined) !== (first.row === undefined) || (w.column === undefined) !== (first.column === undefined))) return undefined
    const spots = written.map((w) => `${w?.column === undefined ? '' : columnLetters(w.column)}${w?.row ?? ''}`), whole = first.row === undefined || first.column === undefined
    return text.slice(0, cut + 1) + (whole && spots.length === 1 ? [...spots, ...spots] : spots).join(':')
  }
  readonly spilledFrom = (value: Value): Value => {
    if (!(value instanceof Range)) return failed(value) ? value : failures.reference
    const first = this.read(value, 0, 0), node = this.#cells.at(value.sheet, value.fromRow, value.fromColumn)
    if (!value.single || node?.kind !== 'spilling') return failures.reference
    const block = this.#evaluation.blockOf(node)
    if (block === undefined) return typeof first === 'object' && first !== null && first.error === '#SPILL!' ? failures.reference : value
    return this.range(value.sheet, value.fromRow, value.fromColumn, value.fromRow + block.rows - 1, value.fromColumn + block.columns - 1)
  }
  readonly about = (range: Range, down: number, right: number): CellFacts => {
    this.#minding.add(this.#here())
    return factsOf(this.#book, this.#sheetAt(range.sheet), range.fromRow + down, range.fromColumn + right)
  }
  readonly sheetName = (sheet: number): string => { this.#naming.add(this.#here()); return this.#sheetAt(sheet).name }
  #sheetAt(number: number): SheetReader {
    const sheet = this.#cells.sheet(number)
    if (sheet === undefined) throw new Error('There is no such sheet')
    return sheet
  }
  readonly hasRoom = (node: CellNode, block: Block): boolean => isFree(this.#cells, node, roomFor(node, block))
  readonly precise = (node: CellNode, value: Scalar): Scalar => {
    if (typeof value !== 'number' || !this.#book.calculation.precisionAsShown) return value
    const cell: Cell | undefined = this.#cells.cellOf(node)
    return cell === undefined ? value : roundedAsShown(value, this.#book.style(cell.style).numberFormat)
  }
}
