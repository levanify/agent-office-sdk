import { Schema } from 'effect'
import { KeptXml, UserText, isRefusal, refuse, type Context, type Refusal } from '@office/core'
import {
  applyChartStep,
  whyNotChartStep,
  type CellBlock,
  type ChartFiles,
  type ChartReader,
  type ChartSeat,
  type ChartStep,
  type ChartWriter,
  type HasCharts,
  type House,
  type WantedSeat,
  type WritesCharts,
} from '@office/draw'
import { blockOf, chartHeld, chartNow, freshChart, heldChart, sheetHouse } from '../calculator/chart-cells.ts'
import { drawingWithId } from '../model/drawing-place.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { SheetId } from '../model/ids.ts'
import { Drawing } from '../model/sheet-parts.ts'
import { DrawingId } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { sizeOfDrawing } from './geometry.ts'
import { amount, words } from './lasting.ts'
import { cornerAt, drawingAt, freeName, units, unitsPerPoint } from './placing-drawings.ts'
import type { Recording } from './recording.ts'
import { locate } from './where.ts'
import { whyProtected } from './writing.ts'

const usualWidth = 480,
  usualHeight = 288,
  mostCells = 100_000
function seenCharts(book: WorkbookReader, editing = false): ChartReader<string> {
  const closed = (sheet: SheetReader): Refusal<'invalid'> | undefined => {
    const why = editing ? whyProtected(sheet, 'objects', 'changing charts') : undefined
    return why === undefined ? undefined : refuse('invalid', why.message)
  }
  const find = (address: string): UserText | Refusal<'invalid'> => {
    const found = drawingAt(book, address, (d) => d.kind === 'chart' && d.chart !== undefined, 'chart')
    return isRefusal(found) ? found : (closed(found.sheet) ?? words(found.drawing.id))
  }
  const files = (at: string): ChartFiles | undefined => {
    const found = drawingWithId(book, at)
    return found === undefined ? undefined : chartNow(book, found.drawing)?.files
  }
  const held = (at: string): ChartFiles | undefined => {
    const found = drawingWithId(book, at)
    return found === undefined ? undefined : heldChart(found.drawing)
  }
  const whole = (at: string): ChartFiles | undefined => {
    const found = drawingWithId(book, at)
    return found === undefined ? undefined : chartNow(book, found.drawing, 'whole')?.files
  }
  const house = (): House => sheetHouse(book)
  const fresh = (files: ChartFiles): ChartFiles => freshChart(book, files, { whole: true }).files
  const cells = (address: string): CellBlock | Refusal<'invalid'> => {
    const found = locate(book, address)
    if (isRefusal(found)) return refuse('invalid', found.message)
    const { sheet, box, whole } = found,
      { used } = sheet,
      rows = whole === 'columns' ? Math.max(1, used.rows) : box.toRow,
      columns = whole === 'rows' ? Math.max(1, used.columns) : box.toColumn
    if ((rows - box.fromRow + 1) * (columns - box.fromColumn + 1) > mostCells)
      return refuse('invalid', `"${address}" holds more than 100,000 cells, which is more than a chart can show`)
    return blockOf(book, sheet, { ...box, toRow: rows, toColumn: columns })
  }
  const seat = (wanted: WantedSeat<string>, context: Context): ChartSeat | Refusal<'invalid'> => {
    if (wanted.x !== undefined || wanted.y !== undefined)
      return refuse(
        'invalid',
        'On a sheet a chart stands at a cell. Leave out x and y, and name the cell at its top left, such as Revenue!H2',
      )
    const corner = cornerAt(book, wanted.on)
    if (isRefusal(corner)) return refuse('invalid', corner.message)
    const shut = closed(corner.sheet)
    if (shut !== undefined) return shut
    const { sheet, from } = corner,
      width = wanted.width ?? usualWidth,
      height = wanted.height ?? usualHeight,
      id = Schema.decodeUnknownSync(DrawingId)(`g_${context.ids.next().replace(/[^0-9A-Za-z]/g, '')}`),
      name = wanted.name === undefined ? freeName(sheet, 'Chart') : words(wanted.name)
    return seatFor(
      { id, anchor: { from, width: units(width), height: units(height), follows: 'place' }, kind: 'chart', name },
      sheet.id,
      width,
      height,
    )
  }
  const seatOf = (at: string): ChartSeat | undefined => {
    const found = drawingWithId(book, at)
    if (found === undefined) return undefined
    const { chart: _chart, overlay: _overlay, ...drawing } = found.drawing,
      size = sizeOfDrawing(book, found.sheet, drawing)
    return seatFor(drawing, found.sheet.id, size.width / unitsPerPoint, size.height / unitsPerPoint)
  }
  const isRoom = (seat: ChartSeat): boolean => {
    const sheet = book.sheet(Schema.decodeUnknownSync(SheetId)(seat.within)),
      drawing = drawingIn(seat)
    return (
      sheet !== undefined &&
      drawing !== undefined &&
      sheet.rows.positionOf(drawing.anchor.from.row) !== undefined &&
      sheet.columns.positionOf(drawing.anchor.from.column) !== undefined
    )
  }
  const copied = (next: ChartSeat, from: string): ChartSeat => {
    const drawing = drawingIn(next),
      part = drawingWithId(book, from)?.drawing.part
    return drawing === undefined || part === undefined
      ? next
      : { ...next, kept: Schema.decodeUnknownSync(KeptXml)(JSON.stringify({ ...drawing, part })) }
  }
  return { find, files, held, whole, house, fresh, cells, seat, seatOf, copied, isRoom }
}
const seatFor = (drawing: Drawing, within: string, width: number, height: number): ChartSeat => ({
  at: words(drawing.id),
  within: words(within),
  name: drawing.name,
  x: amount(0),
  y: amount(0),
  width: amount(width),
  height: amount(height),
  kept: Schema.decodeUnknownSync(KeptXml)(JSON.stringify(drawing)),
})
const drawingIn = (seat: ChartSeat): Drawing | undefined =>
  seat.kept === undefined ? undefined : Schema.decodeUnknownSync(Drawing)(JSON.parse(seat.kept))

type PutDrawings = (sheet: SheetId, drawings: readonly Drawing[]) => void
function writtenCharts(book: Workbook, putDrawings: PutDrawings): ChartWriter<string> {
  const change = (at: string, next: (drawing: Drawing) => Drawing | undefined): void => {
    const sheet = drawingWithId(book, at)?.sheet
    if (sheet !== undefined)
      putDrawings(
        sheet.id,
        sheet.parts.drawings.flatMap((d) => (d.id === at ? (next(d) ?? []) : [d])),
      )
  }
  return {
    ...seenCharts(book, true),
    put: (at, files) => {
      change(at, (drawing) => ({ ...drawing, ...chartHeld(files) }))
      return undefined
    },
    add: (seat, files) => {
      const sheet = book.sheet(Schema.decodeUnknownSync(SheetId)(seat.within)),
        drawing = drawingIn(seat)
      if (sheet !== undefined && drawing !== undefined)
        putDrawings(sheet.id, [...sheet.parts.drawings, { ...drawing, ...chartHeld(files) }])
      return undefined
    },
    take: (at) => {
      change(at, () => undefined)
    },
  }
}
const around = (
  book: WorkbookReader,
): Pick<HasCharts, 'margin' | 'anchorFor' | 'addressOf'> & { readonly kind: 'sheet' } => ({
  kind: 'sheet',
  margin: book.margin,
  anchorFor: book.anchorFor,
  addressOf: book.addressOf,
})
export const chartsRead = (book: WorkbookReader): HasCharts<string> => ({ ...around(book), charts: seenCharts(book) })
export const chartsEdited = (book: WorkbookReader): HasCharts<string> => ({
  ...around(book),
  charts: seenCharts(book, true),
})
const chartsPut = (book: Workbook, putDrawings: PutDrawings): WritesCharts<string> => ({
  ...around(book),
  margin: book.margin,
  charts: writtenCharts(book, putDrawings),
})
export const chartsWritten = (book: Workbook): WritesCharts<string> =>
  chartsPut(book, (sheet, drawings) => {
    book.putPart(sheet, 'drawings', drawings)
  })
export const whyNotFollowed = (
  book: WorkbookReader,
  steps: readonly ChartStep[],
): Refusal<'deleted' | 'unsupported'> | undefined => {
  for (const step of steps) {
    const why = whyNotChartStep(chartsEdited(book), step)
    if (why !== undefined) return refuse(why.refused === 'deleted' ? 'deleted' : 'unsupported', why.message)
  }
  return undefined
}
export function putChartStep(to: Recording, step: ChartStep): void {
  applyChartStep(
    chartsPut(to.book, (sheet, drawings) => {
      to.part(sheet, 'drawings', drawings)
    }),
    { ...step, links: [] },
  )
  to.citedLinks(step.links.map(({ id, link }) => [id, link]))
}
