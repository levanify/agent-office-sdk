import { isRefusal } from '@office/core'
import {
  chartFromCells,
  dataMarker,
  openChartOnSheet,
  readBlock,
  saveChart,
  withCells,
  type CellBlock,
  type ReadBlock,
  type ShownCell,
} from '@office/draw'
import { readXml } from '@office/ooxml'
import {
  boxesOf,
  cellsOf,
  chartHeld,
  heldChart,
  referencesIn,
  seenPlaces,
  sheetHouse,
} from '../calculator/chart-cells.ts'
import { fileFormula, readFormula, storeFormula } from '../calculator/formula-text.ts'
import { columnKey, rowKey, type SheetId } from '../model/ids.ts'
import { shownValue, type Scalar } from '../model/cell.ts'
import type { Drawing } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { bookWithSheets, sheetWithDrawings } from './book-view.ts'
import { withChartData, type KnownSheet } from './chart-data-sheet.ts'
import { formulaText } from './read-formulas.ts'

export interface FoundData {
  readonly sheets: ReadonlySet<SheetId>
  readonly drawings: ReadonlyMap<Drawing['id'], Drawing>
  readonly notes: readonly string[]
}
interface Placed {
  readonly row: number
  readonly column: number
  readonly value: Scalar
  readonly formula: string | undefined
}
const mostCells = 200_000,
  goneRows = 2_147_483_648

class DataSheet {
  readonly #book: WorkbookReader
  readonly #sheet: SheetReader
  readonly #cells = new Map<string, Placed>()
  constructor(book: WorkbookReader, sheet: SheetReader) {
    this.#book = book
    this.#sheet = sheet
    for (const [rowAt, cells] of sheet.filledRows)
      for (const [columnAt, cell] of cells) {
        const row = sheet.rows.positionOf(rowAt) ?? 0,
          column = sheet.columns.positionOf(columnAt) ?? 0,
          value = shownValue(cell)
        if (cell.formula === undefined && value === null) continue
        this.#cells.set(`${row}:${column}`, {
          row,
          column,
          value,
          formula: cell.formula === undefined ? undefined : formulaText(cell.formula, { book, sheet, row, column }),
        })
      }
  }
  readonly #shown = (row: number, column: number): ShownCell | undefined => {
    const found = this.#cells.get(`${row}:${column}`),
      style = this.#sheet.cell(rowKey(row), columnKey(column))?.style,
      value = found?.value ?? null
    const format = style === undefined ? undefined : this.#book.style(style).numberFormat
    return found === undefined
      ? undefined
      : {
          value: typeof value === 'object' && value !== null ? value.error : typeof value === 'boolean' ? null : value,
          formula: found.formula,
          format,
        }
  }
  #same(cell: Placed | undefined, wanted: string | number | null, formula: string | undefined): boolean {
    if (formula === undefined)
      return cell === undefined ? wanted === null : cell.formula === undefined && cell.value === wanted
    if (cell?.formula === undefined) return false
    const where = { book: this.#book, sheet: this.#sheet, row: cell.row, column: cell.column },
      read = readFormula(formula, where)
    return !isRefusal(read) && fileFormula(read, where) === cell.formula
  }
  blocks(): readonly ReadBlock[] | undefined {
    const tops = [...this.#cells.values()]
        .filter((c) => c.column === 1 && c.value === dataMarker)
        .map((c) => c.row)
        .sort((a, b) => a - b),
      found: ReadBlock[] = [],
      known = new Set<string>()
    for (const top of tops) {
      const read = readBlock(this.#shown, top)
      if (read === undefined) return undefined
      for (const [r, row] of read.block.rows.entries())
        for (const [c, cell] of row.entries()) {
          const at = `${top + r}:${c + 1}`
          if (!this.#same(this.#cells.get(at), cell.value ?? null, cell.formula)) return undefined
          known.add(at)
        }
      found.push(read)
    }
    return [...this.#cells.keys()].every((at) => known.has(at)) ? found : undefined
  }
}
const looksLikeOurs = (sheet: SheetReader): boolean => {
  let count = 0,
    ours = false
  for (const cells of sheet.filledRows.values()) {
    count += cells.size
    if (count > mostCells) return false
    ours ||= cells.get(columnKey(1))?.typed === dataMarker
  }
  return ours
}
const mentions = (id: SheetId): ((text: string) => boolean) => {
  const said = new RegExp(`(?<![A-Za-z0-9_])${id}(?![A-Za-z0-9_])`)
  return (text) => said.test(text)
}
function usedElsewhere(book: WorkbookReader, { id, parts }: SheetReader, ours: ReadonlySet<Drawing['id']>): boolean {
  const said = mentions(id)
  if (
    [
      parts.merges,
      parts.links,
      parts.inputRules,
      parts.formatRules,
      parts.tables,
      parts.notes,
      parts.drawings,
      parts.sparklines,
    ].some((list) => list.length > 0) ||
    parts.filter !== null ||
    book.margin.comments.some((c) => said(c.at)) ||
    book.names.some((n) => n.sheet === id || said(n.means.text))
  )
    return true
  return book.sheets.some(
    (s) =>
      s.id !== id &&
      (said(JSON.stringify({ ...s.parts, drawings: s.parts.drawings.filter((d) => !ours.has(d.id)) })) ||
        [...s.filledRows.values()].some((row) =>
          [...row.values()].some((c) =>
            c.formula?.parts.some((p) => typeof p !== 'string' && (p.sheet === id || p.lastSheet === id)),
          ),
        )),
  )
}

const withoutNumbers = (block: CellBlock | undefined): CellBlock | undefined =>
  block === undefined
    ? undefined
    : { ...block, values: block.values.map((row) => row.map((v) => (typeof v === 'number' ? null : v))) }
class Fold {
  readonly #book: WorkbookReader
  readonly #sheet: SheetReader
  readonly #blocks: readonly ReadBlock[]
  constructor(book: WorkbookReader, sheet: SheetReader, blocks: readonly ReadBlock[]) {
    this.#book = book
    this.#sheet = sheet
    this.#blocks = blocks
  }
  drawing(drawing: Drawing): Drawing | undefined {
    const files = heldChart(drawing),
      opened = files === undefined ? undefined : openChartOnSheet(files)
    if (files === undefined || opened?.kind !== 'editable') return undefined
    const block = this.#blocks.find((b) => this.#columnsSaid(drawing).some((row) => row === b.block.first)),
      keys = block === undefined ? undefined : this.#keys(block)
    if (block === undefined || keys === undefined) return undefined
    const made = chartFromCells(
      opened.chart,
      block.plan,
      (from) => this.#column(from, block),
      (from) => this.#stored(from) ?? from,
      keys,
    )
    if (made === undefined) return undefined
    const cells = (from: string): CellBlock | undefined =>
        cellsOf(this.#book, from, { onlyVisible: made.spec.onlyVisible }),
      house = sheetHouse(this.#book),
      now = withCells(made, cells, house)
    const { chart, broken } =
      now.broken === undefined ? now : withCells(made, (from) => withoutNumbers(cells(from)), house)
    return broken === undefined
      ? { ...drawing, ...chartHeld(saveChart(chart, { files, chart: opened.chart })) }
      : undefined
  }
  #columnsSaid({ chart }: Drawing): readonly number[] {
    const said = mentions(this.#sheet.id)
    return (chart === undefined ? [] : referencesIn(readXml(chart))).flatMap((from) =>
      said(from) ? (boxesOf(this.#book, from)?.map((p) => p.box.fromRow) ?? []) : [],
    )
  }
  #column(from: string, { block, plan }: ReadBlock): number | undefined {
    const [found, ...more] = from === '' ? [] : (boxesOf(this.#book, from) ?? [])
    return found === undefined ||
      more.length > 0 ||
      found.sheet.id !== this.#sheet.id ||
      found.box.fromColumn !== found.box.toColumn ||
      found.box.fromRow !== block.first ||
      found.box.toRow !== found.box.fromRow + plan.count - 1
      ? undefined
      : found.box.fromColumn
  }
  #keys({ plan }: ReadBlock): readonly number[] | undefined {
    let keys: readonly number[] | undefined,
      most = 0
    for (const g of [...plan.given, ...plan.labels]) {
      if (g.run === undefined) continue
      const { all, cells } = g.run,
        places = this.#placesOf(all)
      if (places === undefined) return undefined
      const at = cells.map((c) => (c === undefined || c.includes('#REF!') ? -1 : places.indexOf(c))),
        firm = at.filter((i) => i >= 0)
      if (
        cells.some((c, i) => c !== undefined && !c.includes('#REF!') && at[i] === -1) ||
        firm.some((n, i) => i > 0 && n <= (firm[i - 1] ?? 0))
      )
        return undefined
      const filled = cells.filter((c) => c !== undefined).length
      if (filled <= most) continue
      most = filled
      keys = at.map((i, row) => (i < 0 ? goneRows + row : (places.keys[i] ?? 0)))
    }
    return keys ?? Array.from({ length: plan.count }, (_, i) => i)
  }
  #placesOf(all: string): { readonly indexOf: (cell: string) => number; readonly keys: readonly number[] } | undefined {
    const stored = this.#stored(all),
      parts = stored === undefined ? undefined : boxesOf(this.#book, stored)
    if (parts === undefined || parts.length === 0) return undefined
    const spots = parts.flatMap(({ sheet: on, box }) => {
      const seen = seenPlaces(on, box, false)
      return seen.rows.flatMap((r) =>
        seen.columns.map((c) => ({
          on: on.id,
          r,
          c,
          key: box.fromRow === box.toRow && box.fromColumn !== box.toColumn ? on.columns.keyAt(c) : on.rows.keyAt(r),
        })),
      )
    })
    const known = new Map(spots.map((s, i) => [`${s.on}:${s.r}:${s.c}`, i]))
    return {
      keys: spots.map((s, i) => (parts.length > 1 ? i : (s.key ?? i))),
      indexOf: (cell) => {
        const at = this.#stored(cell),
          found = at === undefined ? undefined : boxesOf(this.#book, at)?.[0]
        return found === undefined
          ? -1
          : (known.get(`${found.sheet.id}:${found.box.fromRow}:${found.box.fromColumn}`) ?? -1)
      },
    }
  }
  #stored(text: string): string | undefined {
    const read = readFormula(text, { book: this.#book, sheet: this.#sheet })
    return isRefusal(read) ? undefined : storeFormula({ ...read, kind: 'plain' }).text
  }
}

export function foundChartData(book: WorkbookReader): FoundData {
  const sheets = new Set<SheetId>(),
    drawings = new Map<Drawing['id'], Drawing>(),
    notes: string[] = []
  for (const sheet of book.sheets) {
    if (!looksLikeOurs(sheet)) continue
    const said = mentions(sheet.id),
      users = book.sheets
        .filter((s) => s.id !== sheet.id)
        .flatMap((s) => s.parts.drawings.filter((d) => d.kind === 'chart' && said(d.chart ?? ''))),
      blocks = new DataSheet(book, sheet).blocks()
    const fold = blocks === undefined ? undefined : new Fold(book, sheet, blocks),
      folded = users.map((d) => fold?.drawing(d)),
      whole = folded.filter((d) => d !== undefined)
    if (
      blocks === undefined ||
      whole.length < users.length ||
      usedElsewhere(book, sheet, new Set(users.map((d) => d.id)))
    ) {
      if (users.length > 0)
        notes.push(
          `The sheet ${sheet.name} worked out the bars of ${users.map((d) => d.name).join(', ')} and was changed outside. It stays as an ordinary sheet, and ${users.length === 1 ? 'the chart is an ordinary chart' : 'the charts are ordinary charts'} on its cells`,
        )
      continue
    }
    sheets.add(sheet.id)
    for (const d of whole) drawings.set(d.id, d)
  }
  return { sheets, drawings, notes }
}
export function withoutChartData(book: WorkbookReader, { sheets, drawings }: FoundData): WorkbookReader {
  return sheets.size === 0
    ? book
    : bookWithSheets(
        book,
        book.sheets
          .filter((s) => !sheets.has(s.id))
          .map((s) =>
            s.parts.drawings.some((d) => drawings.has(d.id))
              ? sheetWithDrawings(
                  s,
                  s.parts.drawings.map((d) => drawings.get(d.id) ?? d),
                )
              : s,
          ),
      )
}
const placesIn = ({ chart }: Drawing): string =>
  [...(chart ?? '').matchAll(/<(?:c:f|c15:f|cx:f)(?: [^>]*)?>[^<]*<\//g)].map(([m]) => m).join('')
export function chartDataIn(book: WorkbookReader): {
  readonly known: KnownSheet | undefined
  readonly charts: ReadonlyMap<string, Drawing>
} {
  const found = foundChartData(book),
    at = book.sheets.findIndex((s) => found.sheets.has(s.id)),
    sheet = book.sheets[at],
    known = sheet === undefined ? undefined : { at, sheet }
  const again = new Map(
    known === undefined
      ? []
      : withChartData(withoutChartData(book, found), (_sheet, _row, _column, cell) => cell, known)
          .sheets.flatMap((s) => s.parts.drawings)
          .map((d) => [d.id, d]),
  )
  return {
    known,
    charts: new Map(
      book.sheets
        .flatMap((s) => s.parts.drawings)
        .flatMap((d) => {
          const next = again.get(d.id)
          return d.kind === 'chart' && d.part !== undefined
            ? [[d.part, next !== undefined && placesIn(next) === placesIn(d) ? next : d] as const]
            : []
        }),
    ),
  }
}
