import type { FontBook, Frame } from '@office/draw'
import type { Box } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import type { Cell } from '../model/cell.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { columnPixels } from '../model/column-width.ts'
import { CellLooks } from './cell-looks.ts'
import { drawnObject } from './drawings.ts'
import { DrawnObjects } from './drawn-objects.ts'
import { RowPictures } from './row-pictures.ts'
import { CellMedia } from './cell-media.ts'
import { ShownFormulas } from './shown-formulas.ts'
import { CellPictures } from './cell-pictures.ts'
import { PictureLooks } from './picture-looks.ts'
import { Dress } from './dress.ts'
import { FormulaAnswers } from '../calculator/formula-answers.ts'
import { Lines, pixel, sizedLines } from './lines.ts'
import { RowHeights } from './row-heights.ts'
import type { Asker } from './rules.ts'

export class SheetMetrics {
  readonly book: WorkbookReader
  readonly sheet: SheetReader
  readonly looks: CellLooks
  readonly dress: Dress
  readonly pictures: CellPictures
  readonly formulas: ShownFormulas
  readonly rowPictures = new RowPictures()
  readonly objects = new DrawnObjects((drawing, frame, previous) => drawnObject(drawing, frame, this, previous))
  readonly pictureLooks = new PictureLooks()
  readonly digit: number
  readonly #answers: FormulaAnswers
  readonly #heights: RowHeights
  #rows: Lines
  #columns: Lines
  #merges: Merges
  constructor(book: WorkbookReader, sheet: SheetReader, fonts: FontBook, ask?: Asker) {
    this.book = book
    this.sheet = sheet
    this.looks = new CellLooks(book, sheet, fonts)
    this.#answers = new FormulaAnswers(book)
    this.dress = new Dress(book, sheet, this.looks, ask ?? this.#answers.ask)
    this.pictures = new CellPictures(this.looks, new CellMedia(book), () => ({ zeros: sheet.parts.view.zeros }))
    this.formulas = new ShownFormulas(book, sheet)
    this.digit = this.looks.digitOf(book.style(0).font)
    this.#columns = this.#measureColumns()
    this.#merges = new Merges(sheet)
    this.#heights = new RowHeights(this.looks, sheet)
    this.#rows = this.#heights.now(this.#columns, this.#merges)
  }
  get rows(): Lines {
    return this.#rows
  }
  get columns(): Lines {
    return this.#columns
  }
  get merges(): Merges {
    return this.#merges
  }
  readonly changed = (what: 'cells' | 'sizes' | 'everything' = 'everything'): void => {
    this.looks.changed()
    this.objects.changed()
    this.#answers.changed()
    this.dress.changed()
    this.pictures.changed()
    this.rowPictures.changed()
    if (what === 'everything') this.#merges = new Merges(this.sheet)
    if (what !== 'cells') this.#columns = this.#measureColumns()
    this.#rows = this.#heights.now(this.#columns, this.#merges)
  }
  get notExact(): readonly string[] {
    return [...new Set([...this.pictures.doubts, ...this.dress.notExact()])]
  }
  get frozen(): { readonly rows: number; readonly columns: number; readonly width: number; readonly height: number } {
    const { frozenRows: rows, frozenColumns: columns } = this.sheet.parts.view
    return { rows, columns, width: this.#columns.start(columns + 1), height: this.#rows.start(rows + 1) }
  }
  readonly frameOf = (box: Box): Frame => {
    const x = this.#columns.start(box.fromColumn),
      y = this.#rows.start(box.fromRow)
    return { x, y, width: this.#columns.end(box.toColumn) - x, height: this.#rows.end(box.toRow) - y }
  }
  readonly spotAt = (x: number, y: number): { readonly row: number; readonly column: number } => ({
    row: this.#rows.at(y),
    column: this.#columns.at(x),
  })
  readonly cellAt = (row: number, column: number): Cell | undefined => {
    const r = this.sheet.rows.keyAt(row),
      c = this.sheet.columns.keyAt(column)
    return r === undefined || c === undefined ? undefined : this.sheet.cell(r, c)
  }
  readonly columnPoints = (shown: number): number => columnPixels(shown, this.digit) * pixel
  #measureColumns(): Lines {
    const { columns, columnSizes, parts } = this.sheet,
      usual = this.columnPoints(parts.standardWidth)
    return new Lines(
      columns.length,
      usual,
      sizedLines(columnSizes, columns.positionOf, (size) =>
        size.size === undefined ? usual : this.columnPoints(size.size),
      ),
    )
  }
}
const tall = 2000
export class Merges {
  readonly all: readonly Box[]
  readonly #byRow = new Map<number, readonly Box[]>()
  readonly #tall: readonly Box[]
  constructor(sheet: SheetReader) {
    this.all = sheet.parts.merges.flatMap((area) => boxIn(sheet, area) ?? [])
    this.#tall = this.all.filter((box) => box.toRow - box.fromRow >= tall)
    for (const box of this.all)
      if (box.toRow - box.fromRow < tall)
        for (let row = box.fromRow; row <= box.toRow; row++)
          this.#byRow.set(row, [...(this.#byRow.get(row) ?? []), box])
  }
  readonly at = (row: number, column: number): Box | undefined => {
    const holds = (box: Box): boolean =>
      column >= box.fromColumn && column <= box.toColumn && row >= box.fromRow && row <= box.toRow
    return this.#byRow.get(row)?.find(holds) ?? this.#tall.find(holds)
  }
}
