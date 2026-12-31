import { Schema } from 'effect'
import { KeptXml, isRefusal } from '@office/core'
import {
  chartFiles,
  openChartOnSheet,
  saveChart,
  withCells,
  withoutNote,
  type CellBlock,
  type ChartFiles,
  type ChartTheme,
  type ChartValue,
  type House,
} from '@office/draw'
import {
  attribute,
  child,
  everyElement,
  mapElements,
  readXml,
  textOf,
  withAttributes,
  withChildren,
  writeXml,
  type Element,
} from '@office/ooxml'
import type { ChartNow, Reach } from '../model/fresh-charts.ts'
import type { Box } from '../model/address.ts'
import { LastingFormula, shownValue, type Cell, type FormulaPart, type StoredFormula } from '../model/cell.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { Drawing } from '../model/sheet-parts.ts'
import { themeColourNames, type SheetReader, type WorkbookReader } from '../model/workbook.ts'
import { boxOfReference } from './formula-reference.ts'
import { fileFormula, loadFormula, readFormula, storeFormula } from './formula-text.ts'

export interface Plotted {
  readonly sheet: SheetReader
  readonly box: Box
  readonly rowsWhole: boolean
  readonly columnsWhole: boolean
}
const mostCells = 100_000,
  mark = '`'
const reading: ReadonlySet<string> = new Set(['c:f', 'c15:f', 'c15:sqref', 'cx:f'])
export const referencesIn = (chart: Element): readonly string[] =>
  [...everyElement(chart)].flatMap((e) => (reading.has(e.name) ? [textOf(e)] : []))
export function withReferences(text: string, change: (reference: string) => string): string {
  const tree = readXml(text),
    next = mapElements(tree, (e) => {
      if (!reading.has(e.name)) return e
      const before = textOf(e),
        after = change(before)
      return after === before ? e : withChildren(e, [after])
    })
  return next === tree ? text : writeXml(next, false)
}

const storedText = (text: string): StoredFormula => ({
  kind: 'plain',
  text: Schema.decodeUnknownSync(LastingFormula)(text),
})
export function storedReferences(text: string, book: WorkbookReader): string {
  const [sheet] = book.sheets
  return sheet === undefined
    ? text
    : withReferences(text, (said) => {
        const read = readFormula(said, { book, sheet })
        return isRefusal(read) ? said.replaceAll(mark, mark + mark) : storeFormula({ ...read, kind: 'plain' }).text
      })
}
export function shownReference(text: string, book: WorkbookReader): string {
  const [sheet] = book.sheets
  return sheet === undefined || !text.includes(mark)
    ? text
    : fileFormula(loadFormula(storedText(text)), { book, sheet })
}
export const shownReferences = (text: string, book: WorkbookReader): string =>
  withReferences(text, (said) => shownReference(said, book))
export const followedChart = (
  given: Drawing,
  change: (stored: StoredFormula) => StoredFormula | undefined,
): Drawing => {
  const follow = (said: string): string => (said.includes(mark) ? (change(storedText(said))?.text ?? said) : said),
    drawing = withLinks(given, follow)
  if (drawing.chart === undefined) return drawing
  const next = withReferences(drawing.chart, follow)
  return next === drawing.chart ? drawing : { ...drawing, chart: Schema.decodeUnknownSync(KeptXml)(next) }
}
export function withLinks(drawing: Drawing, change: (link: string) => string): Drawing {
  const { kept } = drawing
  if (kept === undefined || !/ textlink="[^"]/.test(kept)) return drawing
  const next = writeXml(
    mapElements(readXml(kept), (e) => {
      const link = attribute(e, 'textlink') ?? ''
      return link === '' ? e : withAttributes(e, { textlink: change(link) })
    }),
    false,
  )
  return next === kept ? drawing : { ...drawing, kept: Schema.decodeUnknownSync(KeptXml)(next) }
}
export const linksCells = (text: string, book: WorkbookReader, sheet: SheetReader): string => {
  const read = readFormula(text, { book, sheet })
  return isRefusal(read) || read.parts.length !== 1 || typeof read.parts[0] !== 'object'
    ? text
    : storeFormula({ ...read, kind: 'plain', parts: [{ ...read.parts[0], sheet: read.parts[0].sheet ?? sheet.id }] })
        .text
}

function plotted(book: WorkbookReader, parts: readonly FormulaPart[]): readonly Plotted[] | undefined {
  const [first] = book.sheets
  if (first === undefined) return undefined
  const found = parts.flatMap((part): readonly (Plotted | undefined)[] => {
    if (typeof part === 'string') return /^[\s(),]*$/.test(part) ? [] : [undefined]
    const sheet = part.sheet === undefined ? first : book.sheet(part.sheet),
      box = sheet === undefined ? undefined : boxOfReference(sheet, part)
    return [
      part.lastSheet !== undefined || sheet === undefined || box === undefined
        ? undefined
        : { sheet, box, rowsWhole: part.shape === 'columns', columnsWhole: part.shape === 'rows' },
    ]
  })
  const all = found.filter((p) => p !== undefined)
  return all.length === 0 || all.length < found.length ? undefined : all
}
const chartName = /^_xlchart\.v\d+\.\d+$/
export const isChartName = (name: string): boolean => chartName.test(name)
const hiddenName = (book: WorkbookReader, text: string): StoredFormula | undefined =>
  isChartName(text) ? book.names.find((n) => n.sheet === undefined && n.name === text)?.means : undefined
export const withoutHiddenNames = (text: string, book: WorkbookReader): string =>
  withReferences(text, (said) => hiddenName(book, said)?.text ?? said)
export function plottedBy(book: WorkbookReader, text: string): readonly Plotted[] | undefined {
  const { parts } = loadFormula(storedText(text)),
    said =
      parts.length === 1 && typeof parts[0] === 'string'
        ? /^(?:\[0\]|'((?:[^']|'')+)'|([^'!]+))!([^!]+)$/.exec(parts[0])
        : null
  const hidden = hiddenName(book, text)
  if (hidden !== undefined) return plotted(book, loadFormula(hidden).parts)
  if (said === null) return plotted(book, parts)
  const on = book.sheetNamed((said[1] ?? said[2] ?? '').replaceAll("''", "'"))?.id,
    wanted = said[3]?.toLowerCase(),
    all = book.names.filter((n) => n.name.toLowerCase() === wanted),
    name = all.find((n) => n.sheet === on) ?? all.find((n) => n.sheet === undefined)
  return name === undefined ? undefined : plotted(book, loadFormula(name.means).parts)
}
const clipped = ({ sheet, box, rowsWhole, columnsWhole }: Plotted): Box => ({
  ...box,
  toRow: rowsWhole ? Math.max(box.fromRow, Math.min(box.toRow, sheet.used.rows)) : box.toRow,
  toColumn: columnsWhole ? Math.max(box.fromColumn, Math.min(box.toColumn, sheet.used.columns)) : box.toColumn,
})
const valueOf = (cell: Cell | undefined): ChartValue => {
  const v = shownValue(cell)
  return typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : typeof v === 'object' && v !== null ? v.error : v
}

export type LeavingCell = (sheet: SheetId, row: number, column: number, cell: Cell) => Cell
interface Reading {
  readonly onlyVisible: boolean
  readonly leaving?: LeavingCell | undefined
}
export const isHidden = (sheet: SheetReader, row: RowKey | undefined, column: ColumnKey | undefined): boolean =>
  (row !== undefined && sheet.rowSizes.get(row)?.hidden === true) ||
  (column !== undefined && sheet.columnSizes.get(column)?.hidden === true)
export interface SeenPlaces {
  readonly none: boolean
  readonly rows: readonly number[]
  readonly columns: readonly number[]
  readonly hiddenRows: readonly number[]
  readonly hiddenColumns: readonly number[]
}
export function seenPlaces(sheet: SheetReader, box: Box, onlyVisible: boolean): SeenPlaces {
  const places = (first: number, last: number): readonly number[] =>
      Array.from({ length: last - first + 1 }, (_, i) => first + i),
    rows = places(box.fromRow, box.toRow),
    columns = places(box.fromColumn, box.toColumn),
    chosen = onlyVisible && (rows.length > 1 || columns.length > 1)
  const hiddenRows = chosen ? rows.filter((r) => isHidden(sheet, sheet.rows.keyAt(r), undefined)) : [],
    hiddenColumns = chosen ? columns.filter((c) => isHidden(sheet, undefined, sheet.columns.keyAt(c))) : []
  if (hiddenRows.length === rows.length || hiddenColumns.length === columns.length)
    return { none: true, rows, columns, hiddenRows: [], hiddenColumns: [] }
  const goneRows = new Set(hiddenRows),
    goneColumns = new Set(hiddenColumns)
  return {
    none: false,
    rows: hiddenRows.length === 0 ? rows : rows.filter((r) => !goneRows.has(r)),
    columns: hiddenColumns.length === 0 ? columns : columns.filter((c) => !goneColumns.has(c)),
    hiddenRows,
    hiddenColumns,
  }
}
function oneBlock(
  book: WorkbookReader,
  sheet: SheetReader,
  box: Box,
  from: CellBlock['from'],
  { onlyVisible, leaving }: Reading,
): CellBlock {
  const { none, rows: atRows, columns: atColumns } = seenPlaces(sheet, box, onlyVisible),
    rows = atRows.map((r) => sheet.rows.keyAt(r)),
    columns = atColumns.map((c) => sheet.columns.keyAt(c))
  const cells = rows.map((row, i) =>
      columns.map((column, j) => {
        const cell = none || row === undefined || column === undefined ? undefined : sheet.cell(row, column)
        return cell === undefined || leaving === undefined
          ? cell
          : leaving(sheet.id, atRows[i] ?? 0, atColumns[j] ?? 0, cell)
      }),
    ),
    all = cells.flat()
  return {
    values: cells.map((r) => r.map(valueOf)),
    formats: cells.map((r) => r.map((c) => (c === undefined ? undefined : book.style(c.style).numberFormat))),
    rowKeys: rows.map((k) => k ?? 0),
    columnKeys: columns.map((k) => k ?? 0),
    from,
    old: all.filter((c) => c?.result?.state === 'may_be_old' || c?.result?.state === 'out_of_date').length,
    missing: all.filter((c) => c?.result?.state === 'missing').length,
    waits: (row, column) => {
      const cell = cells[row]?.[column]
      return cell?.formula !== undefined && (cell.result === undefined || cell.result.state === 'missing')
    },
  }
}
export function blockOf(book: WorkbookReader, sheet: SheetReader, box: Box): CellBlock {
  return oneBlock(
    book,
    sheet,
    box,
    (top, left, bottom, right) => {
      const fromRow = sheet.rows.keyAt(box.fromRow + top),
        toRow = sheet.rows.keyAt(box.fromRow + bottom),
        fromColumn = sheet.columns.keyAt(box.fromColumn + left),
        toColumn = sheet.columns.keyAt(box.fromColumn + right)
      if (fromRow === undefined || toRow === undefined || fromColumn === undefined || toColumn === undefined)
        return undefined
      const fixed = { fromRow: true, fromColumn: true, toRow: true, toColumn: true },
        shape = top === bottom && left === right ? 'cell' : 'range'
      return storeFormula({
        kind: 'plain',
        parts: [
          { sheet: sheet.id, lastSheet: undefined, shape, area: { fromRow, toRow, fromColumn, toColumn }, fixed },
        ],
        area: undefined,
      }).text
    },
    { onlyVisible: false },
  )
}
export function boxesOf(
  book: WorkbookReader,
  text: string,
): readonly { readonly sheet: SheetReader; readonly box: Box }[] | undefined {
  const parts = plottedBy(book, text)?.map((p) => ({ sheet: p.sheet, box: clipped(p) })),
    total =
      parts?.reduce((sum, { box }) => sum + (box.toRow - box.fromRow + 1) * (box.toColumn - box.fromColumn + 1), 0) ?? 0
  return total > mostCells ? undefined : parts
}
export function cellsOf(book: WorkbookReader, text: string, reading: Reading): CellBlock | undefined {
  const parts = boxesOf(book, text)
  if (parts === undefined) return undefined
  const [first, ...rest] = parts.map(({ sheet, box }) => oneBlock(book, sheet, box, () => undefined, reading))
  if (first === undefined || rest.length === 0) return first
  const down =
    [first, ...rest].every((b) => b.values[0]?.length === 1) && [first, ...rest].some((b) => b.values.length > 1)
  return rest.reduce(
    (a, b): CellBlock =>
      down
        ? {
            ...a,
            values: [...a.values, ...b.values],
            formats: [...a.formats, ...b.formats],
            rowKeys: undefined,
            old: a.old + b.old,
            missing: a.missing + b.missing,
          }
        : {
            ...a,
            values: [[...a.values.flat(), ...b.values.flat()]],
            formats: [[...a.formats.flat(), ...b.formats.flat()]],
            rowKeys: undefined,
            columnKeys: undefined,
            old: a.old + b.old,
            missing: a.missing + b.missing,
          },
    first,
  )
}

export const chartTheme = ({ theme }: Pick<WorkbookReader, 'theme'>): ChartTheme => ({
  colours: new Map(
    themeColourNames.flatMap((name, i): readonly (readonly [string, string])[] => {
      const colour = theme.colours[i]
      return colour === undefined ? [] : [[name, colour]]
    }),
  ),
  heading: theme.major,
  body: theme.minor,
})
export const sheetHouse = (book: Pick<WorkbookReader, 'calculation' | 'theme'>): House => ({
  size: 10,
  background: true,
  from1904: book.calculation.date1904,
  theme: () => chartTheme(book),
})
export function freshChart(
  book: WorkbookReader,
  files: ChartFiles,
  {
    opening = false,
    whole = false,
    leaving,
  }: { readonly opening?: boolean; readonly whole?: boolean; readonly leaving?: LeavingCell } = {},
): ChartNow {
  const opened = openChartOnSheet(files)
  if (opened.kind === 'kept') return { files, broken: undefined }
  const { chart, broken } = withCells(
    opened.chart,
    (from) => cellsOf(book, from, { onlyVisible: !whole && opened.chart.spec.onlyVisible, leaving }),
    sheetHouse(book),
    opening,
  )
  return { files: saveChart(chart, { files, chart: opened.chart }), broken }
}
export const heldChart = ({ chart, overlay }: Drawing): ChartFiles | undefined =>
  chart === undefined ? undefined : chartFiles({ xml: chart, ...(overlay === undefined ? {} : { overlay }) })
const hidesSomething = (book: WorkbookReader): boolean =>
  book.sheets.some(({ rowSizes, columnSizes }) =>
    [...rowSizes.values(), ...columnSizes.values()].some((size) => size.hidden === true),
  )
export function chartNow(book: WorkbookReader, drawing: Drawing, reach: Reach = 'shown'): ChartNow | undefined {
  const work = (): ChartNow | undefined => {
    if (reach === 'shown' && !hidesSomething(book)) return chartNow(book, drawing, 'whole')
    const files = heldChart(drawing)
    return files === undefined ? undefined : freshChart(book, files, { whole: reach === 'whole' })
  }
  return book.freshCharts === undefined ? work() : book.freshCharts.of(drawing, reach, work)
}
const keptText = (e: Element): KeptXml => Schema.decodeUnknownSync(KeptXml)(writeXml(e, false))
export const chartHeld = ({ xml, overlay }: ChartFiles): Pick<Drawing, 'chart' | 'overlay'> => ({
  chart: keptText(xml),
  overlay: overlay === undefined ? undefined : keptText(overlay),
})

const keyed: ReadonlySet<string> = new Set([
  'c:dPt',
  'c:dLbl',
  'cx:dataPt',
  'cx:dataLabel',
  'cx:dataLabelHidden',
  'ao:memory',
])
export function openedChart(
  book: WorkbookReader,
  xml: Element,
  overlay: Element | undefined,
): Pick<Drawing, 'chart' | 'overlay'> {
  const text = storedReferences(writeXml(xml, false), book),
    files: ChartFiles = { xml: readXml(text), overlay },
    marked = [...everyElement(files.xml)].some((e) => keyed.has(e.name))
  return marked
    ? chartHeld(freshChart(book, files, { opening: true }).files)
    : { chart: Schema.decodeUnknownSync(KeptXml)(text), overlay: overlay === undefined ? undefined : keptText(overlay) }
}
export interface WrittenChart {
  readonly text: string
  readonly xml: () => Element
  readonly overlay: Element | undefined
}
export function chartToWrite(book: WorkbookReader, drawing: Drawing, leaving?: LeavingCell): WrittenChart | undefined {
  const files = heldChart(drawing)
  if (files === undefined) return undefined
  const now = (): ChartFiles => freshChart(book, files, leaving === undefined ? {} : { leaving }).files,
    derived =
      files.xml.name === 'cx:chartSpace' || [...everyElement(files.xml)].some((e) => e.name === 'ao:memory')
        ? now()
        : files,
    shown = (xml: Element): string => shownReferences(writeXml(withoutNote(xml), false), book)
  return {
    text: `${shown(derived.xml)}${drawing.overlay ?? ''}`,
    xml: () => readXml(shown(now().xml)),
    overlay: derived.overlay,
  }
}
export const plotsOnlyVisible = (xml: Element): boolean =>
  !/^(?:0|false)$/.test(attribute(child(child(xml, 'c:chart'), 'c:plotVisOnly'), 'val') ?? '1')
export function oldCells(book: WorkbookReader, files: ChartFiles): number {
  const onlyVisible = plotsOnlyVisible(files.xml)
  let old = 0
  for (const e of everyElement(files.xml))
    if (e.name === 'c:numRef' || e.name === 'cx:numDim') {
      const f = child(e, e.name === 'c:numRef' ? 'c:f' : 'cx:f')?.children[0],
        block = typeof f === 'string' ? cellsOf(book, f, { onlyVisible }) : undefined
      old += (block?.old ?? 0) + (block?.missing ?? 0)
    }
  return old
}
