import { sized } from './whole-lists.ts'
import { visiblePivotValue } from './pivot-value.ts'
import type { ErrorValue, Scalar } from '../model/cell.ts'
import { fromR1C1 } from './r1c1-address.ts'
import { readSpot } from '../model/address.ts'
import { kindsBesideCells, type BesideCells } from '../model/beside-cells.ts'
import { mostColumns, mostRows } from '../model/ids.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import { legacyGeneration, type SheetReader, type WorkbookReader } from '../model/workbook.ts'
import type { CellFacts, Desk } from '../values/desk.ts'
import type { LineIndex } from '../values/line-index.ts'
import { Block, Lambda, LeftOut, Range, Several, failed, failures, rangesIn, type Value } from '../values/value.ts'
import { agree } from './agreeing.ts'
import { asleep, onlyValue } from './cell-grid.ts'
import type { CellNode } from './cell-node.ts'
import { lastSpilled } from './last-spilled.ts'
import type { Cells } from './cells.ts'
import type { Workplace } from './compile.ts'
import type { Evaluation } from './evaluation.ts'
import { readerOfLoads } from './excel-loads.ts'
import { factsOf } from './facts.ts'
import type { SheetWords } from './formula-tokens.ts'
import { Names } from './names.ts'
import { Patterns } from './patterns.ts'
import { Programs } from './programs.ts'
import { drawn } from './random.ts'
import { testRecords } from './record-test.ts'
import { isFree, roomFor } from './room.ts'
import { roundedAsShown } from './shown-digits.ts'
import { SharedSteps } from './shared-steps.ts'
import { stampOf } from './stamps.ts'
import { tableIn, wholeTable, type TableWords } from './table-words.ts'
import type { Moment } from './today.ts'

const deepestLambda = 160,
  mostCells = 4_000_000
export class Desktop implements Workplace {
  readonly #book: WorkbookReader
  readonly #evaluation: Evaluation
  readonly #patterns = new Patterns()
  readonly #loads = readerOfLoads()
  readonly steps = new SharedSteps()
  readonly #asking: ReadonlyMap<BesideCells, Set<CellNode>> = new Map(
    kindsBesideCells.map((kind) => [kind, new Set<CellNode>()]),
  )
  #asked = new Set<BesideCells>()
  #cells: Cells
  #programs: Programs
  #names: Names
  #moment: Moment | undefined
  #lambdas = 0
  readonly #draws = new Map<CellNode, number>()
  constructor(book: WorkbookReader, evaluation: Evaluation, cells: Cells) {
    this.#book = book
    this.#evaluation = evaluation
    this.#cells = cells
    this.#programs = new Programs(cells, this, this.#patterns)
    this.#names = new Names(book, cells, this.#programs)
  }
  readonly leave = (): void => this.#cells.close()
  readonly sitWith = (cells: Cells): Programs => {
    this.#cells = cells
    this.#programs = new Programs(cells, this, this.#patterns)
    this.#names = new Names(this.#book, cells, this.#programs)
    for (const nodes of this.#asking.values()) nodes.clear()
    this.#draws.clear()
    return this.#programs
  }
  #excelLoads(node: CellNode): boolean {
    const formula = this.#cells.cellOf(node.owner ?? node)?.formula
    return formula === undefined || this.#loads(formula)
  }
  readonly keepsFromFile = (
    node: CellNode,
    { state, value }: Pick<CellNode, 'state' | 'value'>,
    ours: Scalar,
  ): boolean =>
    (state === 'saved' || state === 'may_be_old' || state === 'out_of_date') &&
    !agree(value, ours) &&
    !this.#excelLoads(node)
  readonly onlyDoubted = (node: CellNode, { state }: Pick<CellNode, 'state'>): boolean =>
    state === 'may_be_old' && this.#cells.cellOf(node)?.result?.state === 'saved' && !this.#excelLoads(node)
  get programs(): Programs {
    return this.#programs
  }
  readonly asking = (kind: BesideCells): ReadonlySet<CellNode> => this.#asking.get(kind) ?? new Set()
  readonly takeAsked = (): ReadonlySet<BesideCells> => {
    const asked = this.#asked
    this.#asked = new Set()
    return asked
  }
  #ask(kind: BesideCells): CellNode {
    const here = this.#here()
    this.#asking.get(kind)?.add(here)
    this.#asked.add(kind)
    return here
  }
  readonly stampsOf = (node: CellNode, declared: readonly BesideCells[], ranges: readonly Range[]): string => {
    const kinds = kindsBesideCells.filter((kind) => declared.includes(kind) || this.asking(kind).has(node)),
      asked = { node, ranges, sheetAt: (number: number) => this.#cells.sheet(number), moment: this.#moment },
      settings = this.roundsAsShown ? `shown ${this.formatOf(node)}` : ''
    return `${settings}${this.date1904 ? '1904' : ''}${kinds.map((kind) => ` ${kind} ${stampOf(this.#book, kind, asked)}`).join('')}`
  }
  get names(): Names {
    return this.#names
  }
  readonly readNamesAgain = (): void => {
    this.#names = new Names(this.#book, this.#cells, this.#programs)
  }
  get moment(): Moment | undefined {
    return this.#moment
  }
  set moment(next: Moment | undefined) {
    this.#moment = next
  }
  #here(): CellNode {
    const { current } = this.#evaluation
    if (current === undefined) throw new Error('No cell is being worked out')
    return current
  }
  get sheet(): number {
    return this.#here().at.sheet
  }
  get row(): number {
    return this.#here().at.row
  }
  get column(): number {
    return this.#here().at.column
  }
  get plainFormula(): boolean {
    return this.#here().kind === 'plain'
  }
  get calculationGeneration(): 12 | 15 | undefined {
    return legacyGeneration(this.#book.calculation.legacyCalcId)
  }
  get legacyTextArguments(): boolean {
    return this.calculationGeneration === 15
  }
  readonly currencyRegion = (): 'US' | 'GB' => this.#book.calculation.currencyRegion ?? 'US'
  get macRoman(): boolean {
    this.#ask('character set')
    return this.#book.calculation.characterSet === 'mac-roman'
  }
  get date1904(): boolean {
    return this.#book.calculation.date1904
  }
  get textIsZero(): boolean {
    return this.#cells.sheet(this.sheet)?.parts.oldFormulaRules === true
  }
  get sheetCount(): number {
    return this.#cells.count
  }
  get today(): number {
    return Math.floor(this.now)
  }
  get now(): number {
    this.#ask('day')
    if (this.#moment === undefined) throw this.#evaluation.signals.noDay
    return this.#moment.serial
  }
  readonly random = (): number => {
    const here = this.#ask('draws')
    if (this.#evaluation.keepsDraw(here)) throw this.#evaluation.signals.noDraw
    const before = this.#draws.get(here) ?? 0
    this.#draws.set(here, before + 1)
    return drawn(this.#book.calculation.random, here.name, before)
  }
  readonly forgetCell = (node: CellNode): void => {
    for (const nodes of this.#asking.values()) nodes.delete(node)
    this.#draws.delete(node)
  }
  readonly startCell = (): void => {
    const here = this.#here()
    this.#draws.delete(here)
    this.#asking.get('day')?.delete(here)
  }
  readonly read = (range: Range, down: number, right: number): Scalar => {
    const row = range.fromRow + down,
      column = range.fromColumn + right
    const plain = range.cell > 0 ? undefined : this.#cells.plain(range.sheet, row, column)
    if (plain !== undefined) return plain
    const node = range.cell > 0 ? this.#cells.node(range.cell) : this.#cells.at(range.sheet, row, column)
    return node === undefined ? null : this.#evaluation.read(node)
  }
  readonly visit = (range: Range, take: (value: Scalar, down: number, right: number) => boolean | undefined): void => {
    const grid = this.#cells.grid(range.sheet)
    if (grid === undefined) return
    if (range.single) {
      take(this.read(range, 0, 0), 0, 0)
      return
    }
    this.#cells.rust?.gather(range)
    const rows = grid.filledRows
    for (let i = grid.firstFrom(range.fromRow); i < rows.length; i++) {
      const row = rows[i] ?? 0
      if (row > range.toRow) return
      const line = grid.row(row),
        values = grid.valuesIn(row)
      this.spend((1 + Math.max(0, Math.min(range.toColumn, (line?.length ?? 0) - 1) - range.fromColumn + 1)) / 8)
      if (line === undefined) continue
      for (let c = range.fromColumn, last = Math.min(range.toColumn, line.length - 1); c <= last; c++) {
        const id = line[c] ?? 0
        if (id === onlyValue) {
          if (take(values?.[c] ?? null, row - range.fromRow, c - range.fromColumn) === false) return
          continue
        }
        if (id === asleep) {
          const value = this.#cells.plain(range.sheet, row, c) ?? null
          if (take(value, row - range.fromRow, c - range.fromColumn) === false) return
          continue
        }
        const node = id === 0 ? undefined : this.#cells.node(id)
        if (
          node !== undefined &&
          take(this.#evaluation.read(node), row - range.fromRow, c - range.fromColumn) === false
        )
          return
      }
    }
  }
  readonly indexed = (line: Range): LineIndex | undefined => this.#cells.indexed(line, this.date1904)
  readonly extent = (range: Range): { readonly rows: number; readonly columns: number } => {
    if (range.single) return { rows: 1, columns: 1 }
    const grid = this.#cells.grid(range.sheet)
    return {
      rows: Math.max(0, Math.min(range.rows, (grid?.height ?? 0) - range.fromRow + 1)),
      columns: Math.max(0, Math.min(range.columns, (grid?.width ?? 0) - range.fromColumn + 1)),
    }
  }
  readonly range = (
    sheet: number,
    fromRow: number,
    fromColumn: number,
    toRow: number,
    toColumn: number,
  ): Range | ErrorValue => {
    if (
      fromRow < 1 ||
      fromColumn < 1 ||
      toRow > mostRows ||
      toColumn > mostColumns ||
      sheet < 0 ||
      sheet >= this.#cells.count
    )
      return failures.reference
    return this.#noted(new Range(sheet, fromRow, fromColumn, toRow, toColumn))
  }
  #noted(range: Range): Range {
    const { current } = this.#evaluation,
      watched = this.#cells.watched(range.sheet)
    if (current !== undefined && watched !== undefined) current.watch(watched.watch(range))
    return range
  }
  readonly one = (value: Value): Scalar => {
    if (typeof value !== 'object' || value === null) return value
    if (value instanceof Range) {
      if (value.single) return this.read(value, 0, 0)
      const { at } = this.#here()
      if (value.columns === 1 && at.row >= value.fromRow && at.row <= value.toRow)
        return this.read(value, at.row - value.fromRow, 0)
      if (value.rows === 1 && at.column >= value.fromColumn && at.column <= value.toColumn)
        return this.read(value, 0, at.column - value.fromColumn)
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
    this.spend((rows * columns) / 8)
    const values: Scalar[] = sized(rows * columns).fill(null)
    this.visit(value, (v, down, right) => {
      values[down * columns + right] = v
      return undefined
    })
    return new Block(value.rows, value.columns, values, { rows, columns, rest: null }, value)
  }
  readonly testRecords: Desk['testRecords'] = (...args) => testRecords(this, this.#cells, this.#names, ...args)
  readonly spend = (work: number): void => {
    this.#evaluation.spend(work)
  }
  readonly onlyExcelKnows = (): never => {
    throw this.#evaluation.signals.onlyExcel
  }
  readonly deeper = (run: () => Value): Value => {
    if (this.#lambdas >= deepestLambda) return this.onlyExcelKnows()
    this.#lambdas++
    this.spend(1)
    try {
      return run()
    } finally {
      this.#lambdas--
    }
  }
  readonly named = (name: string, words: SheetWords | undefined): Value | undefined => {
    if (words?.book !== undefined) return this.onlyExcelKnows()
    const { at } = this.#here(),
      found = this.#names.find(name, words, at)
    if (found === 'no such sheet') return failures.reference
    if (found === undefined)
      return words === undefined && this.#names.table(name, at) !== undefined
        ? this.tableNamed(name, wholeTable)
        : undefined
    const { pattern } = found
    if (pattern === undefined) return this.onlyExcelKnows()
    const references = this.#names.references(found, at)
    for (const range of rangesIn(references)) this.#noted(range)
    return this.deeper(() => pattern.run({ references, words: undefined }))
  }
  readonly tableNamed = (name: string, words: TableWords): Value => {
    const found = this.#names.tableRange(name, words, this.#here().at)
    return found instanceof Range ? this.#noted(found) : found
  }
  readonly spotNamed = (text: string, words: SheetWords | undefined): Value => {
    if (words?.book !== undefined) return this.onlyExcelKnows()
    const ranges = this.#names.spotRanges(text, words, this.#here().at).map((range) => this.#noted(range)),
      [only] = ranges
    return only === undefined ? failures.reference : ranges.length === 1 ? only : new Several(ranges)
  }
  readonly rangeNamed = (address: string, style: 'A1' | 'R1C1'): Value => {
    const { at } = this.#here(),
      text = address.trim()
    if (text.includes('[') && text.includes(']') && text.includes('!')) return this.onlyExcelKnows()
    if (style === 'A1' && text.length > 1 && text.endsWith('#'))
      return this.spilledFrom(this.rangeNamed(text.slice(0, -1), style))
    const table = style === 'A1' ? tableIn(text) : undefined
    if (table !== undefined && this.#names.table(table.name, at) !== undefined)
      return table.words.rows.includes('this row') ? this.onlyExcelKnows() : this.tableNamed(table.name, table.words)
    const spot = readSpot(style === 'R1C1' ? (fromR1C1(text, at) ?? '') : text),
      on = spot?.sheet === undefined ? at.sheet : this.#cells.numberNamed(spot.sheet)
    if (spot?.box !== undefined)
      return on === undefined
        ? failures.reference
        : this.range(on, spot.box.fromRow, spot.box.fromColumn, spot.box.toRow, spot.box.toColumn)
    const cut = text.lastIndexOf('!'),
      sheet = cut < 0 ? undefined : text.slice(0, cut).replace(/^'|'$/g, '').replaceAll("''", "'")
    const value = this.named(
      text.slice(cut + 1),
      sheet === undefined ? undefined : { book: undefined, first: sheet, last: undefined },
    )
    return value instanceof Range || value instanceof Several || (value !== undefined && failed(value))
      ? value
      : failures.reference
  }
  readonly spilledFrom = (value: Value): Value => {
    if (!(value instanceof Range)) return failed(value) ? value : failures.reference
    const first = this.read(value, 0, 0),
      node = this.#cells.at(value.sheet, value.fromRow, value.fromColumn)
    if (value.single && node?.kind === 'plain') return value
    if (!value.single || node?.kind !== 'spilling') return failures.reference
    const block = this.#evaluation.blockOf(node)
    if (block === undefined) {
      if (typeof first === 'object' && first !== null && first.error === '#SPILL!') return failures.reference
      return this.#noted(lastSpilled(value, node, this.#cells, this.spend))
    }
    return this.range(
      value.sheet,
      value.fromRow,
      value.fromColumn,
      value.fromRow + block.rows - 1,
      value.fromColumn + block.columns - 1,
    )
  }
  readonly pivotValue = (where: Range, measure: string, pairs: readonly (readonly [string, Scalar])[]): Scalar =>
    visiblePivotValue(this, this.#book, this.#sheetAt(where.sheet), where, measure, pairs)
  readonly about = (range: Range, down: number, right: number): CellFacts =>
    factsOf(this.#book, this.#sheetAt(range.sheet), range.fromRow + down, range.fromColumn + right, (kind) => {
      this.#ask(kind)
    })
  get title(): string {
    this.#ask('names')
    return this.#book.title
  }
  readonly sheetName = (sheet: number): string => {
    this.#ask('names')
    return this.#sheetAt(sheet).name
  }
  #sheetAt(number: number): SheetReader {
    const sheet = this.#cells.sheet(number)
    if (sheet === undefined) throw new Error('There is no such sheet')
    return sheet
  }
  readonly hasRoom = (node: CellNode, block: Block): boolean => {
    this.#ask('merges')
    return isFree(this.#cells, node, roomFor(node, block))
  }
  get roundsAsShown(): boolean {
    return this.#book.calculation.precisionAsShown
  }
  readonly precise = (node: CellNode, value: Scalar): Scalar =>
    typeof value !== 'number' || !this.roundsAsShown ? value : roundedAsShown(value, this.formatOf(node))
  readonly formatOf = (node: CellNode): string =>
    this.#book.style(
      this.#cells.cellOf(node)?.style ??
        inheritedStyle(this.#sheetAt(node.at.sheet), node.at.rowKey, node.at.columnKey),
    ).numberFormat
}
