import type { FormulaShape } from '../model/formula-shape.ts'
import type { SeenLink } from '@office/draw/editor'
import type { Cell } from '../model/cell.ts'
import { FreshCharts } from '../model/fresh-charts.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import { layoutIn } from '../model/meaning.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { spotOfLink } from '../changing/linked-cells.ts'
import { seenWith } from '../read/seen-with.ts'
import { keysOfNumber, numberOfCell, type Reader } from './waiting-marks.ts'

type Cells = ReadonlyMap<SheetId, ReadonlySet<number>>
type Follow = (changed: readonly Reader[], done: (users: Cells) => void) => void
type Source = Pick<SeenLink, 'state' | 'at'>
interface Linked {
  readonly version: number
  readonly links: readonly Source[]
  readonly cells: readonly Reader[]
}
const noNumber = { error: '#REF!' } as const,
  none: ReadonlyMap<SheetId, ReadonlySet<number>> = new Map()
const withoutNumber = (cell: Cell): Cell =>
  cell.formula === undefined
    ? { ...cell, typed: noNumber, rich: undefined }
    : { ...cell, result: { state: 'calculated', value: noNumber } }
const isSame = (a: Cells, b: Cells): boolean =>
  a.size === b.size &&
  [...a].every(([sheet, cells]) => b.get(sheet)?.size === cells.size && [...cells].every((n) => b.get(sheet)?.has(n)))

class SheetWithoutNumbers implements SheetReader {
  readonly #of: SheetReader
  #lost: ReadonlySet<number> = new Set()
  #rows: ReadonlySet<RowKey> = new Set()
  constructor(of: SheetReader) {
    this.#of = of
  }
  get of(): SheetReader {
    return this.#of
  }
  get id(): SheetId {
    return this.#of.id
  }
  get name(): string {
    return this.#of.name
  }
  get visibility(): SheetReader['visibility'] {
    return this.#of.visibility
  }
  get rows(): SheetReader['rows'] {
    return this.#of.rows
  }
  get columns(): SheetReader['columns'] {
    return this.#of.columns
  }
  get rowSizes(): SheetReader['rowSizes'] {
    return this.#of.rowSizes
  }
  get columnSizes(): SheetReader['columnSizes'] {
    return this.#of.columnSizes
  }
  get parts(): SheetReader['parts'] {
    return this.#of.parts
  }
  get part(): string | undefined {
    return this.#of.part
  }
  get used(): SheetReader['used'] {
    return this.#of.used
  }
  get filledRows(): SheetReader['filledRows'] {
    return new Map([...this.#of.filledRows].map(([row, line]) => [row, this.#line(row, line)]))
  }
  readonly without = (lost: ReadonlySet<number>): this => {
    if (lost !== this.#lost) {
      this.#lost = lost
      this.#rows = new Set([...lost].map((n) => keysOfNumber(n).row))
    }
    return this
  }
  readonly cell = (row: RowKey, column: ColumnKey): Cell | undefined => {
    const cell = this.#of.cell(row, column)
    return cell !== undefined && this.#isLost(cell, row, column) ? withoutNumber(cell) : cell
  }
  readonly formulaShape = (row: RowKey, column: ColumnKey): FormulaShape | undefined =>
    this.#of.formulaShape?.(row, column)
  readonly cellsIn = (row: RowKey): ReadonlyMap<ColumnKey, Cell> | undefined => {
    const line = this.#of.cellsIn(row)
    return line === undefined ? undefined : this.#line(row, line)
  }
  readonly maySpillTo = (row?: RowKey, column?: ColumnKey): boolean => this.#of.maySpillTo?.(row, column) ?? true
  #isLost({ spilledFrom }: Cell, row: RowKey, column: ColumnKey): boolean {
    return (
      this.#lost.has(numberOfCell(row, column)) ||
      (spilledFrom !== undefined && this.#lost.has(numberOfCell(spilledFrom.row, spilledFrom.column)))
    )
  }
  #line(row: RowKey, line: ReadonlyMap<ColumnKey, Cell>): ReadonlyMap<ColumnKey, Cell> {
    return this.#rows.has(row) || this.maySpillTo()
      ? new Map(
          [...line].map(([column, cell]) => [column, this.#isLost(cell, row, column) ? withoutNumber(cell) : cell]),
        )
      : line
  }
}
export class LostCells {
  readonly #follow: Follow
  readonly #tell: () => void
  readonly #sheets = new Map<SheetId, SheetWithoutNumbers>()
  #linked: Linked | undefined
  #cells: Cells = none
  #turn = 0
  #shown: { readonly book: WorkbookReader; readonly version: number; readonly as: WorkbookReader } | undefined
  constructor(follow: Follow, tell: () => void) {
    this.#follow = follow
    this.#tell = tell
  }
  get turn(): number {
    return this.#turn
  }
  readonly saysAt = (sheet: SheetId, row: RowKey, column: ColumnKey): string | undefined => {
    const cell = numberOfCell(row, column)
    if (this.#cells.get(sheet)?.has(cell) !== true) return undefined
    return this.#linked?.cells.some((c) => c.sheet === sheet && c.cell === cell) === true
      ? 'The cell that this number came from is gone'
      : 'This uses a number that is gone from the file it came from'
  }
  readonly look = (version: number, links: readonly Source[]): void => {
    if (this.#linked?.version === version && this.#linked.links === links) return
    const cells = links.flatMap(({ state, at }): readonly Reader[] => {
        const spot = state === 'gone' ? spotOfLink(at) : undefined
        return spot === undefined ? [] : [{ sheet: spot.sheet, cell: numberOfCell(spot.row, spot.column) }]
      }),
      linked = { version, links, cells }
    this.#linked = linked
    if (cells.length === 0) {
      this.#take(none)
      return
    }
    this.#take(this.#with(cells, this.#cells))
    this.#follow(cells, (users) => {
      if (this.#linked === linked) this.#take(this.#with(cells, users))
    })
  }
  readonly shown = (book: WorkbookReader, hostVersion: number): WorkbookReader => {
    const version = hostVersion + this.#turn,
      known = this.#shown
    if (this.#cells.size === 0) return book
    if (known?.book === book && known.version === version) return known.as
    const as = {
      ...seenWith(book, { sheet: this.#sheet }),
      seen: book.seen,
      freshCharts: new FreshCharts(),
      layoutOf: (sheet: SheetReader) => layoutIn(book, book.sheet(sheet.id) ?? sheet),
    }
    this.#shown = { book, version, as }
    return as
  }
  readonly #sheet = (sheet: SheetReader): SheetReader => {
    const lost = this.#cells.get(sheet.id),
      known = this.#sheets.get(sheet.id)
    if (lost === undefined) return sheet
    const now = known?.of === sheet ? known : new SheetWithoutNumbers(sheet)
    this.#sheets.set(sheet.id, now)
    return now.without(lost)
  }
  #with(cells: readonly Reader[], users: Cells): Cells {
    const all = new Map([...users].map(([sheet, its]) => [sheet, new Set(its)]))
    for (const { sheet, cell } of cells) all.set(sheet, (all.get(sheet) ?? new Set<number>()).add(cell))
    return all
  }
  #take(cells: Cells): void {
    if (isSame(cells, this.#cells)) return
    this.#cells = cells
    this.#turn++
    this.#tell()
  }
}
