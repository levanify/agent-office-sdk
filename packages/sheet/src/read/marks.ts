import type { Place } from '@office/core'
import type { Box } from '../model/address.ts'
import { crosses, sizeOf } from '../model/boxes.ts'
import { shownValue, type Cell, type Formula } from '../model/cell.ts'
import type { ColumnKey, RowKey } from '../model/ids.ts'
import { boxOfReference } from '../calculator/formula-reference.ts'
import {
  blockAt,
  headingsAbove,
  labelIn,
  labelOf,
  layoutIn,
  unitsBeside,
  unitsOver,
  type Label,
  type SheetLayout,
} from '../model/meaning.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { withoutNoise } from '../model/digits.ts'
import { CellCounts, eachFilled } from './cell-counts.ts'
import { spotIn } from './places.ts'

function print(text: string): string {
  let a = 0xdeadbeef,
    b = 0x41c6ce57,
    c = 0x9e3779b9
  for (let i = 0; i < text.length; i++) {
    const n = text.charCodeAt(i)
    a = Math.imul(a ^ n, 2_654_435_761)
    b = Math.imul(b ^ n, 1_597_334_677)
    c = Math.imul(c ^ n, 3_266_489_909) ^ (c >>> 15)
  }
  return [a ^ (b >>> 16), b ^ (c >>> 13), c ^ (a >>> 11)].map((n) => (n >>> 0).toString(36).padStart(7, '0')).join('')
}
const printOfNames = (names: readonly unknown[]): string =>
  print(JSON.stringify(names).toLowerCase().replace(/\s+/g, ' '))
const mostInputs = 10_000,
  widest = 100_000
export class Marks {
  readonly #book: WorkbookReader
  readonly #cited: readonly { readonly at: string; readonly says: string }[]
  readonly #labels = new Map<string, Map<number, Label | undefined>>()
  readonly #named = new Map<string, { readonly columns: ReadonlySet<number>; readonly print: string }>()
  readonly #units = new Map<string, string>()
  readonly #counts = new CellCounts()
  readonly #said = new Map<string, Map<number, string>>()
  readonly #headings = new Map<string, readonly string[]>()
  readonly #places = new Map<string, { readonly sheet: SheetReader; readonly box: Box } | undefined>()
  constructor(book: WorkbookReader) {
    this.#book = book
    this.#cited = [
      ...book.margin.links.map((l) => ({ at: l.at, says: `${l.id}/${l.mark}` })),
      ...book.margin.sources.map((s) => ({
        at: s.at,
        says: `${s.id}/${s.upload ?? ''}/${s.web ?? ''}/${s.page ?? ''}`,
      })),
    ]
  }
  readonly of = (place: Place): string | undefined => {
    const spot = spotIn(this.#book, place)
    if (spot === undefined) return undefined
    const { sheet, box } = spot,
      { rows, columns } = sizeOf(box)
    if (rows === 1 && columns === 1)
      return `${place}|${print(JSON.stringify([this.#cell(sheet, box.fromRow, box.fromColumn), this.#unitsAt(sheet, box.fromRow)]))}|${this.#called(sheet, box)}`
    const spots: { readonly row: number; readonly column: number }[] = [],
      layout = layoutIn(this.#book, sheet)
    eachFilled(sheet, box, (_cell, row, column) => {
      spots.push({ row, column })
    })
    const filled = spots
      .sort((a, b) => (a.row === b.row ? a.column - b.column : a.row - b.row))
      .map(({ row, column }) => `${row - box.fromRow}/${column - box.fromColumn} ${this.#cell(sheet, row, column)}`)
    return `${place}|${print(JSON.stringify([rows, columns, filled, [...unitsOver(layout, box), ...unitsBeside(layout, box)]]))}|${this.#called(sheet, box)}`
  }
  #cell(sheet: SheetReader, row: number, column: number): string {
    const known = this.#said.get(sheet.id) ?? new Map<number, string>(),
      key = row * widest + column,
      old = known.get(key)
    if (old !== undefined) return old
    const made = this.#make(sheet, row, column)
    known.set(key, made)
    this.#said.set(sheet.id, known)
    return made
  }
  #headingsAt(sheet: SheetReader, layout: SheetLayout, row: number, column: number): readonly string[] {
    const block = blockAt(layout, row)
    if (block === undefined || row <= block.headings) return []
    const key = `${sheet.id}/${block.top}/${column}`,
      made = this.#headings.get(key) ?? headingsAbove(sheet, layout, row, column)
    this.#headings.set(key, made)
    return made
  }
  #unitsAt(sheet: SheetReader, row: number): readonly string[] {
    const layout = layoutIn(this.#book, sheet),
      block = blockAt(layout, row),
      key = `${sheet.id}/${block === undefined ? `row ${row}` : block.top}`,
      made = this.#units.get(key) ?? print(JSON.stringify(unitsOver(layout, { fromRow: row, toRow: row })))
    this.#units.set(key, made)
    return [made, ...(layout.units.get(row)?.line ?? [])]
  }
  #labelIn(sheet: SheetReader, row: number): Label | undefined {
    const known = this.#labels.get(sheet.id) ?? new Map<number, Label | undefined>()
    if (known.has(row)) return known.get(row)
    const made = labelIn(sheet, row)
    known.set(row, made)
    this.#labels.set(sheet.id, known)
    return made
  }
  #labelsOver(sheet: SheetReader, { fromRow, toRow, fromColumn, toColumn }: Box): string {
    const key = `${sheet.id}/${fromRow}/${toRow}`,
      rows = Array.from({ length: this.#named.has(key) ? 0 : Math.max(0, toRow - fromRow + 1) }, (_, i) =>
        this.#labelIn(sheet, fromRow + i),
      ),
      named = this.#named.get(key) ?? {
        columns: new Set(rows.flatMap((label) => (label === undefined ? [] : [label.at]))),
        print: printOfNames(rows.map((label) => label?.text ?? '')),
      }
    this.#named.set(key, named)
    if (fromColumn !== toColumn || !named.columns.has(fromColumn)) return named.print
    return printOfNames(
      Array.from({ length: Math.max(0, toRow - fromRow + 1) }, (_, i) => {
        const label = this.#labelIn(sheet, fromRow + i)
        return label?.at === fromColumn ? (labelOf(sheet, fromRow + i, fromColumn) ?? '') : (label?.text ?? '')
      }),
    )
  }
  #make(sheet: SheetReader, row: number, column: number): string {
    const rowKey = sheet.rows.keyAt(row),
      columnKey = sheet.columns.keyAt(column),
      cell = rowKey === undefined || columnKey === undefined ? undefined : sheet.cell(rowKey, columnKey),
      layout = layoutIn(this.#book, sheet)
    if (rowKey === undefined || columnKey === undefined) return ''
    return JSON.stringify([
      withoutNoise(shownValue(cell)),
      cell?.result?.state ?? 'typed',
      cell?.formula === undefined ? '' : this.#reads(sheet, cell.formula, rowKey, columnKey),
      cell === undefined ? '' : this.#book.style(cell.style).numberFormat,
      this.#headingsAt(sheet, layout, row, column),
      this.#labelIn(sheet, row)?.text ?? '',
      this.#origins(sheet, { fromRow: row, toRow: row, fromColumn: column, toColumn: column }),
      cell === undefined ? '' : this.#inputs(sheet, cell),
    ])
  }
  #called(sheet: SheetReader, box: Box): string {
    const layout = layoutIn(this.#book, sheet),
      { fromRow, fromColumn } = box,
      toRow = Math.min(box.toRow, sheet.used.rows),
      toColumn = Math.min(box.toColumn, sheet.used.columns),
      columns = Array.from({ length: Math.max(0, toColumn - fromColumn + 1) }, (_, i) =>
        this.#headingsAt(sheet, layout, fromRow, fromColumn + i),
      )
    return `${this.#labelsOver(sheet, { fromRow, toRow, fromColumn, toColumn: box.toColumn })}.${printOfNames(columns)}`
  }
  #reads(home: SheetReader, formula: Formula, row: RowKey, column: ColumnKey): string {
    const own = (key: number, its: number): number | 'own' => (key === its ? 'own' : key)
    return JSON.stringify(
      formula.parts.map((part) =>
        typeof part === 'string' || (part.sheet ?? home.id) !== home.id
          ? part
          : [
              part.shape,
              part.fixed.fromRow,
              part.fixed.toRow,
              part.fixed.fromColumn,
              part.fixed.toColumn,
              own(part.area.fromRow, row),
              own(part.area.toRow, row),
              own(part.area.fromColumn, column),
              own(part.area.toColumn, column),
            ],
      ),
    )
  }
  #inputs(home: SheetReader, cell: Cell): readonly unknown[] {
    return (cell.formula?.parts ?? []).flatMap((part): readonly unknown[] => {
      if (typeof part === 'string') return []
      const sheet = part.sheet === undefined ? home : this.#book.sheet(part.sheet),
        box = sheet === undefined ? undefined : boxOfReference(sheet, part)
      if (sheet === undefined || box === undefined) return ['gone']
      const { typed, worked } =
        part.shape === 'cell' || part.shape === 'range'
          ? this.#counts.of(sheet, { ...box, toRow: Math.min(box.toRow, box.fromRow + mostInputs) })
          : { typed: 0, worked: 0 }
      return [[sizeOf(box), typed, worked, this.#origins(sheet, box)]]
    })
  }
  #origins(sheet: SheetReader, box: Box): readonly string[] {
    if (this.#cited.length === 0) return []
    return this.#cited.flatMap(({ at, says }) => {
      const known = this.#places.has(at) ? this.#places.get(at) : spotIn(this.#book, at)
      this.#places.set(at, known)
      return known !== undefined && known.sheet.id === sheet.id && crosses(box, known.box) ? [says] : []
    })
  }
}
export const marks = (book: WorkbookReader): ((place: Place) => string | undefined) => new Marks(book).of
export const markOf = (book: WorkbookReader, place: Place): string | undefined => new Marks(book).of(place)
