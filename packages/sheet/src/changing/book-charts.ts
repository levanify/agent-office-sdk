import { KeptXml, UserText, isRefusal, refuse, type Context, type Refusal } from '@office/core'
import type { CellBlock, ChartFiles, ChartReader, ChartSeat, ChartWriter, HasCharts, House, WantedSeat, WritesCharts } from '@office/draw'
import { blockOf, chartHeld, chartNow, freshChart, heldChart, sheetHouse } from '../calculator/chart-cells.ts'
import { drawingWithId } from '../model/drawing-place.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { SheetId } from '../model/ids.ts'
import { Drawing, DrawingId } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { sizeOfDrawing } from './geometry.ts'
import { amount, words } from './lasting.ts'
import { cornerAt, drawingAt, freeName, units, unitsPerPoint } from './placing-drawings.ts'
import { locate } from './where.ts'
import { whyProtected } from './writing.ts'

const usualWidth = 480, usualHeight = 288, mostCells = 100_000
class SeenCharts implements ChartReader {
  readonly #book: WorkbookReader
  readonly #editing: boolean
  constructor(book: WorkbookReader, editing = false) { this.#book = book; this.#editing = editing }
  readonly find = (address: string): UserText | Refusal<'invalid'> => {
    const found = drawingAt(this.#book, address, (d) => d.kind === 'chart' && d.chart !== undefined, 'chart')
    return isRefusal(found) ? found : this.#closed(found.sheet) ?? words(found.drawing.id)
  }
  #closed(sheet: SheetReader): Refusal<'invalid'> | undefined {
    const why = this.#editing ? whyProtected(sheet, 'objects', 'changing charts') : undefined
    return why === undefined ? undefined : refuse('invalid', why.message)
  }
  readonly files = (at: string): ChartFiles | undefined => { const found = drawingWithId(this.#book, at); return found === undefined ? undefined : chartNow(this.#book, found.drawing)?.files }
  readonly held = (at: string): ChartFiles | undefined => { const found = drawingWithId(this.#book, at); return found === undefined ? undefined : heldChart(found.drawing) }
  readonly house = (): House => sheetHouse(this.#book)
  readonly fresh = (files: ChartFiles): ChartFiles => freshChart(this.#book, files).files
  readonly cells = (address: string): CellBlock | Refusal<'invalid'> => {
    const found = locate(this.#book, address)
    if (isRefusal(found)) return refuse('invalid', found.message)
    const { sheet, box, whole } = found, { used } = sheet, rows = whole === 'columns' ? Math.max(1, used.rows) : box.toRow, columns = whole === 'rows' ? Math.max(1, used.columns) : box.toColumn
    if ((rows - box.fromRow + 1) * (columns - box.fromColumn + 1) > mostCells) return refuse('invalid', `"${address}" holds more than 100,000 cells, which is more than a chart can show`)
    return blockOf(this.#book, sheet, { ...box, toRow: rows, toColumn: columns })
  }
  readonly seat = (wanted: WantedSeat, context: Context): ChartSeat | Refusal<'invalid'> => {
    if (wanted.x !== undefined || wanted.y !== undefined) return refuse('invalid', 'On a sheet a chart stands at a cell. Leave out x and y, and name the cell at its top left, such as Revenue!H2')
    const corner = cornerAt(this.#book, wanted.on)
    if (isRefusal(corner)) return refuse('invalid', corner.message)
    const closed = this.#closed(corner.sheet)
    if (closed !== undefined) return closed
    const { sheet, from } = corner, width = wanted.width ?? usualWidth, height = wanted.height ?? usualHeight, id = DrawingId.parse(`g_${context.ids.next().replace(/[^0-9A-Za-z]/g, '')}`), name = wanted.name === undefined ? freeName(sheet, 'Chart') : words(wanted.name)
    return seatFor({ id, anchor: { from, width: units(width), height: units(height), follows: 'place' }, kind: 'chart', name }, sheet.id, width, height)
  }
  readonly seatOf = (at: string): ChartSeat | undefined => {
    const found = drawingWithId(this.#book, at)
    if (found === undefined) return undefined
    const { chart: _chart, overlay: _overlay, part: _part, ...drawing } = found.drawing, size = sizeOfDrawing(this.#book, found.sheet, drawing)
    return seatFor(drawing, found.sheet.id, size.width / unitsPerPoint, size.height / unitsPerPoint)
  }
  readonly isRoom = (seat: ChartSeat): boolean => {
    const sheet = this.#book.sheet(SheetId.parse(seat.within)), drawing = drawingIn(seat)
    return sheet !== undefined && drawing !== undefined && sheet.rows.positionOf(drawing.anchor.from.row) !== undefined && sheet.columns.positionOf(drawing.anchor.from.column) !== undefined
  }
}
const seatFor = (drawing: Drawing, within: string, width: number, height: number): ChartSeat =>
  ({ at: words(drawing.id), within: words(within), name: drawing.name, x: amount(0), y: amount(0), width: amount(width), height: amount(height), kept: KeptXml.parse(JSON.stringify(drawing)) })
const drawingIn = (seat: ChartSeat): Drawing | undefined => (seat.kept === undefined ? undefined : Drawing.parse(JSON.parse(seat.kept)))

function writtenCharts(book: Workbook): ChartWriter {
  const change = (at: string, next: (drawing: Drawing) => Drawing | undefined): void => {
    const sheet = drawingWithId(book, at)?.sheet
    if (sheet !== undefined) book.putPart(sheet.id, 'drawings', sheet.parts.drawings.flatMap((d) => (d.id === at ? next(d) ?? [] : [d])))
  }
  return {
    ...new SeenCharts(book, true),
    put: (at, files) => { change(at, (drawing) => ({ ...drawing, ...chartHeld(files) })) },
    add: (seat, files) => {
      const sheet = book.sheet(SheetId.parse(seat.within)), drawing = drawingIn(seat)
      if (sheet !== undefined && drawing !== undefined) book.putPart(sheet.id, 'drawings', [...sheet.parts.drawings, { ...drawing, ...chartHeld(files) }])
      return undefined
    },
    take: (at) => { change(at, () => undefined) },
  }
}
const around = (book: WorkbookReader): Pick<HasCharts, 'margin' | 'anchorFor' | 'addressOf'> & { readonly kind: 'sheet' } => ({ kind: 'sheet', margin: book.margin, anchorFor: book.anchorFor, addressOf: book.addressOf })
export const chartsRead = (book: WorkbookReader): HasCharts => ({ ...around(book), charts: new SeenCharts(book) })
export const chartsEdited = (book: WorkbookReader): HasCharts => ({ ...around(book), charts: new SeenCharts(book, true) })
export const chartsWritten = (book: Workbook): WritesCharts => ({ ...around(book), margin: book.margin, charts: writtenCharts(book) })
