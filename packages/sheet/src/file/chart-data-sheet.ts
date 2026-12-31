import { Schema } from 'effect'
import { UserText, isRefusal } from '@office/core'
import {
  Margin,
  chartOnCells,
  dataBlockOf,
  holdsDerived,
  openChart,
  planOf,
  saveChart,
  withCells,
  type Chart,
  type DataBlock,
  type DataCell,
  type Planned,
} from '@office/draw'
import { startCalculating } from '../calculator/start-calculating.ts'
import { boxesOf, cellsOf, chartHeld, freshChart, heldChart, isHidden, sheetHouse } from '../calculator/chart-cells.ts'
import { placesOf } from '../calculator/chart-places.ts'
import { readFormula, storeFormula } from '../calculator/formula-text.ts'
import { Axis } from '../model/axis.ts'
import { shownValue, type Formula, type Scalar } from '../model/cell.ts'
import { SheetId, columnKey, rowKey } from '../model/ids.ts'
import { Workbook } from '../model/open-workbook.ts'
import { LineSize, SheetParts, emptyParts, type Drawing } from '../model/sheet-parts.ts'
import { StyleTable, plainStyle, type CellStyle } from '../model/style.ts'
import { Sheet, type SheetReader, type WorkbookReader } from '../model/workbook.ts'
import { bookWithSheets, sheetWithDrawings } from './book-view.ts'
import type { Leaving } from './what-leaves.ts'
const readLineSize = Schema.decodeUnknownSync(LineSize),
  readSheetId = Schema.decodeUnknownSync(SheetId),
  readUserText = Schema.decodeUnknownSync(UserText)

export interface KnownSheet {
  readonly sheet: SheetReader
  readonly at: number
}
interface Derived {
  readonly drawing: Drawing
  readonly chart: Chart
  readonly planned: Planned
  readonly top: number
  readonly block: DataBlock
}
const usualName = 'Chart data',
  derivedText = /<ao:(?:finance|straight)\s/,
  longest = 8_000,
  noMoment = '2000-01-01T00:00:00'

function freeName(book: WorkbookReader, wanted: string): string {
  let name = wanted
  for (let n = 2; book.sheetNamed(name) !== undefined; n++) name = `${usualName} ${n}`
  return name
}
function derivedCharts(book: WorkbookReader, leaving: Leaving['cell']): readonly Derived[] {
  const found: Derived[] = []
  let top = 1
  for (const drawing of book.sheets.flatMap((s) => s.parts.drawings)) {
    const held =
        drawing.kind === 'chart' && drawing.chart !== undefined && derivedText.test(drawing.chart)
          ? heldChart(drawing)
          : undefined,
      now = held === undefined ? undefined : freshChart(book, held, { leaving }),
      opened =
        held === undefined || now === undefined ? undefined : openChart(now.broken === undefined ? now.files : held)
    if (opened?.kind !== 'editable' || !holdsDerived(opened.chart)) continue
    const { chart } = opened,
      planned = planOf(chart, drawing.name, (from) => placesOf(book, from, chart.spec.onlyVisible)),
      block = planned === undefined ? undefined : dataBlockOf(planned.plan, top)
    if (
      planned === undefined ||
      block === undefined ||
      block.rows.some((r) => r.some((c) => (c.formula?.length ?? 0) > longest))
    )
      continue
    found.push({ drawing, chart, planned, top, block })
    top += block.rows.length
  }
  return found
}

class Looks {
  readonly #all: CellStyle[]
  readonly #known = new Map<string, number>()
  readonly #plain: CellStyle
  constructor(book: WorkbookReader) {
    this.#all = [...book.styles]
    for (const [i, style] of this.#all.entries()) {
      const key = keyOf(style)
      if (!this.#known.has(key)) this.#known.set(key, i)
    }
    this.#plain = book.styles[0] ?? plainStyle()
  }
  get all(): readonly CellStyle[] {
    return this.#all
  }
  for({ format, heading }: DataCell): number {
    const wanted: CellStyle = {
        ...this.#plain,
        numberFormat: readUserText(format ?? 'General'),
        font: { ...this.#plain.font, bold: heading === true },
      },
      key = keyOf(wanted),
      known = this.#known.get(key)
    if (known !== undefined) return known
    const { fromFile: _fromFile, named: _named, ...style } = wanted
    this.#known.set(key, this.#all.push(style) - 1)
    return this.#all.length - 1
  }
}
const keyOf = (style: CellStyle): string => JSON.stringify({ ...style, fromFile: undefined, named: undefined })
const bare = {
  typed: null,
  rich: undefined,
  formula: undefined,
  result: undefined,
  spilledFrom: undefined,
  style: 0,
} as const

function fill(sheet: Sheet, book: WorkbookReader, charts: readonly Derived[], looks: Looks): void {
  for (const { block, top } of charts)
    for (const [r, row] of block.rows.entries())
      for (const [c, cell] of row.entries()) {
        if (cell.formula === undefined && (cell.value ?? null) === null) continue
        const style = looks.for(cell),
          made =
            cell.formula === undefined
              ? undefined
              : readFormula(cell.formula, { book, sheet, row: top + r, column: c + 1 })
        if (isRefusal(made)) throw new Error(`A formula for a chart cannot be read: ${made.refused}`)
        const formula: Formula | undefined = made === undefined ? undefined : { ...made, kind: 'plain' }
        sheet.putCell(rowKey(top + r), columnKey(c + 1), {
          ...bare,
          style,
          formula,
          typed:
            formula === undefined
              ? typeof cell.value === 'string'
                ? readUserText(cell.value)
                : (cell.value ?? null)
              : null,
        })
      }
}
function calculate(sheet: Sheet, book: WorkbookReader, charts: readonly Derived[], leaving: Leaving['cell']): void {
  const copies = new Map<SheetId, Sheet>(),
    copyOf = (s: SheetReader): Sheet => {
      const made =
        copies.get(s.id) ??
        new Sheet(s.id, s.name, emptyParts(), {
          rows: new Axis(rowKey, s.rows.runs),
          columns: new Axis(columnKey, s.columns.runs),
        })
      copies.set(s.id, made)
      return made
    }
  const from = new Set(
    charts.flatMap(({ planned: { plan } }) =>
      [...plan.labels, ...plan.given].flatMap((g) => (g.run === undefined ? [] : [g.run.all])),
    ),
  )
  for (const text of from) {
    const read = readFormula(text, { book, sheet }),
      stored = isRefusal(read) ? text : storeFormula({ ...read, kind: 'plain' }).text
    for (const { sheet: source, box } of boxesOf(book, stored) ?? [])
      for (let r = box.fromRow; r <= box.toRow; r++)
        for (let c = box.fromColumn; c <= box.toColumn; c++) {
          const row = source.rows.keyAt(r),
            column = source.columns.keyAt(c),
            cell = row === undefined || column === undefined ? undefined : source.cell(row, column)
          if (row !== undefined && isHidden(source, row, undefined))
            copyOf(source).putRowSize(row, readLineSize({ hidden: true, level: 0, folded: false }))
          if (row !== undefined && column !== undefined && cell !== undefined)
            copyOf(source).putCell(row, column, { ...bare, typed: shownValue(leaving(source.id, r, c, cell)) })
        }
  }
  for (const s of book.sheets) if (s.id !== sheet.id) copyOf(s)
  const trial = new Workbook({
    title: '',
    sheets: [...copies.values(), sheet],
    styles: new StyleTable([plainStyle()]),
    names: book.names,
    calculation: { ...book.calculation, mode: 'auto' },
    outside: book.outside,
    theme: book.theme,
    unknownParts: [],
    kept: new Map(),
    margin: new Margin(),
    changedHere: false,
    originalDoubt: undefined,
  })
  startCalculating(trial).recalculate({
    touched: { cells: [], everything: true, moved: new Set(), offered: [] },
    now: noMoment,
    fresh: 'no',
  })
}

export function withChartData(book: WorkbookReader, leaving: Leaving['cell'], known?: KnownSheet): WorkbookReader {
  const charts = derivedCharts(book, leaving)
  if (charts.length === 0) return book
  const was = known === undefined || book.sheet(known.sheet.id) !== undefined ? undefined : known.sheet,
    looks = new Looks(book)
  const sheet = new Sheet(
    was?.id ?? freeId(book),
    freeName(book, was?.name ?? usualName),
    was?.parts ?? Schema.decodeUnknownSync(SheetParts)({ ...emptyParts(), standardWidth: 14 }),
    undefined,
    was?.part,
  )
  sheet.show(was?.visibility ?? 'hidden')
  for (const [column, size] of was?.columnSizes ?? []) sheet.putColumnSize(column, size)
  for (const [row, size] of was?.rowSizes ?? []) sheet.putRowSize(row, size)
  const at = Math.min(known?.at ?? book.sheets.length, book.sheets.length),
    among = (sheets: readonly SheetReader[]): readonly SheetReader[] => [
      ...sheets.slice(0, at),
      sheet,
      ...sheets.slice(at),
    ],
    draft = bookWithSheets(book, among(book.sheets))
  fill(sheet, draft, charts, looks)
  calculate(sheet, draft, charts, leaving)
  if (was !== undefined) keepOldDigits(sheet, was, looks.all)
  const full = bookWithSheets(book, among(book.sheets), looks.all),
    drawn = new Map(charts.map((c) => [c.drawing.id, onSheet(c, full, sheet, leaving)]))
  return bookWithSheets(
    book,
    among(
      book.sheets.map((s) =>
        s.parts.drawings.some((d) => drawn.has(d.id))
          ? sheetWithDrawings(
              s,
              s.parts.drawings.map((d) => drawn.get(d.id) ?? d),
            )
          : s,
      ),
    ),
    looks.all,
  )
}
const digits = 1e-12,
  close = (a: Scalar, b: Scalar): boolean =>
    typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) <= Math.abs(a) * digits
function keepOldDigits(sheet: Sheet, was: SheetReader, styles: readonly CellStyle[]): void {
  for (const [row, cells] of sheet.filledRows)
    for (const [column, cell] of cells) {
      const before = was.cell(row, column),
        result =
          cell.formula !== undefined && close(shownValue(cell), shownValue(before)) ? before?.result : cell.result,
        style =
          before !== undefined && styles[before.style]?.numberFormat === styles[cell.style]?.numberFormat
            ? before.style
            : cell.style
      sheet.putCell(row, column, { ...cell, result, style })
    }
}
const freeId = (book: WorkbookReader): SheetId => {
  let id = readSheetId('w_chartdata')
  for (let n = 2; book.sheet(id) !== undefined; n++) id = readSheetId(`w_chartdata${n}`)
  return id
}
function onSheet(
  { drawing, chart, planned, block }: Derived,
  book: WorkbookReader,
  sheet: Sheet,
  leaving: Leaving['cell'],
): Drawing {
  const { first } = block,
    fixed = { fromRow: true, fromColumn: true, toRow: true, toColumn: true }
  const refOf = (a: number, b: number): string =>
    storeFormula({
      kind: 'plain',
      area: undefined,
      parts: [
        {
          sheet: sheet.id,
          lastSheet: undefined,
          shape: planned.plan.count === 1 && a === b ? 'cell' : 'range',
          fixed,
          area: {
            fromRow: rowKey(first),
            toRow: rowKey(first + planned.plan.count - 1),
            fromColumn: columnKey(a),
            toColumn: columnKey(b),
          },
        },
      ],
    }).text
  const next = chartOnCells(chart, planned, refOf),
    files = heldChart(drawing)
  if (next === undefined || files === undefined) return drawing
  const { chart: full } = withCells(
    next,
    (from) => cellsOf(book, from, { onlyVisible: chart.spec.onlyVisible, leaving }),
    sheetHouse(book),
  )
  return { ...drawing, ...chartHeld(saveChart(full, { files, chart })) }
}
