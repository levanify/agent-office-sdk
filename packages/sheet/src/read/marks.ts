import type { Place } from '@office/core'
import { storeFormula } from '../calculator/formula-text.ts'
import type { Box } from '../model/address.ts'
import { contains, sizeOf } from '../model/boxes.ts'
import { shownValue, type Cell } from '../model/cell.ts'
import { boxOfReference } from '../calculator/formula-reference.ts'
import { headingsAbove, labelOf, layoutIn, unitsOver } from '../model/meaning.ts'
import { placeOfCell } from '../model/place.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { spotIn } from './places.ts'

function print(text: string): string {
  let a = 0xdeadbeef, b = 0x41c6ce57, c = 0x9e3779b9
  for (let i = 0; i < text.length; i++) { const n = text.charCodeAt(i); a = Math.imul(a ^ n, 2_654_435_761); b = Math.imul(b ^ n, 1_597_334_677); c = Math.imul(c ^ n, 3_266_489_909) ^ c >>> 15 }
  return [a ^ b >>> 16, b ^ c >>> 13, c ^ a >>> 11].map((n) => (n >>> 0).toString(36).padStart(7, '0')).join('')
}
const mostInputs = 10_000
function eachFilled(sheet: SheetReader, box: Box, look: (cell: Cell, row: number, column: number) => void): void {
  const { fromRow, toRow, fromColumn, toColumn } = box
  const line = (row: number, cells: SheetReader['filledRows'] extends ReadonlyMap<unknown, infer Line> ? Line | undefined : never): void => {
    for (const [key, cell] of cells ?? []) { const column = sheet.columns.positionOf(key); if (column !== undefined && column >= fromColumn && column <= toColumn) look(cell, row, column) }
  }
  if (toRow - fromRow < sheet.filledRows.size) for (let row = fromRow; row <= toRow; row++) { const key = sheet.rows.keyAt(row); if (key !== undefined) line(row, sheet.cellsIn(key)) }
  else for (const [key, cells] of sheet.filledRows) { const row = sheet.rows.positionOf(key); if (row !== undefined && row >= fromRow && row <= toRow) line(row, cells) }
}
export class Marks {
  readonly #book: WorkbookReader
  readonly #cited: readonly { readonly at: string; readonly says: string }[]
  readonly #rows = new Map<string, readonly [string | undefined, readonly string[]]>()
  readonly #said = new Map<string, string>()
  readonly #places = new Map<string, { readonly sheet: SheetReader; readonly box: Box } | undefined>()
  constructor(book: WorkbookReader) {
    this.#book = book
    this.#cited = [...book.margin.links.map((l) => ({ at: l.at, says: `${l.id}/${l.mark}` })), ...book.margin.sources.map((s) => ({ at: s.at, says: `${s.id}/${s.upload ?? ''}/${s.web ?? ''}/${s.page ?? ''}` }))]
  }
  readonly of = (place: Place): string | undefined => {
    const spot = spotIn(this.#book, place)
    if (spot === undefined) return undefined
    const { sheet, box } = spot, { rows, columns } = sizeOf(box)
    if (rows === 1 && columns === 1) return `${place}|${print(this.#cell(sheet, box.fromRow, box.fromColumn))}`
    const filled: string[] = []
    eachFilled(sheet, box, (_cell, row, column) => { filled.push(this.#cell(sheet, row, column)) })
    return `${place}|${print(`${rows}/${columns}/${filled.join('\n')}`)}`
  }
  #cell(sheet: SheetReader, row: number, column: number): string {
    const key = `${sheet.id}/${row}/${column}`, made = this.#said.get(key) ?? this.#make(sheet, row, column)
    this.#said.set(key, made)
    return made
  }
  #aboutRow(sheet: SheetReader, row: number): readonly [string | undefined, readonly string[]] {
    const key = `${sheet.id}/${row}`, made = this.#rows.get(key) ?? [labelOf(sheet, row), unitsOver(sheet, layoutIn(this.#book, sheet), row)] as const
    this.#rows.set(key, made)
    return made
  }
  #make(sheet: SheetReader, row: number, column: number): string {
    const rowKey = sheet.rows.keyAt(row), columnKey = sheet.columns.keyAt(column), cell = rowKey === undefined || columnKey === undefined ? undefined : sheet.cell(rowKey, columnKey), layout = layoutIn(this.#book, sheet)
    if (rowKey === undefined || columnKey === undefined) return ''
    return JSON.stringify([
      placeOfCell(sheet.id, rowKey, columnKey), shownValue(cell), cell?.result?.state ?? 'typed', cell?.formula === undefined ? '' : storeFormula(cell.formula).text, cell === undefined ? '' : this.#book.style(cell.style).numberFormat,
      headingsAbove(sheet, layout, row, column), ...this.#aboutRow(sheet, row), this.#origins(sheet, { fromRow: row, toRow: row, fromColumn: column, toColumn: column }), cell === undefined ? '' : this.#inputs(sheet, cell),
    ])
  }
  #inputs(home: SheetReader, cell: Cell): readonly unknown[] {
    return (cell.formula?.parts ?? []).flatMap((part): readonly unknown[] => {
      if (typeof part === 'string') return []
      const sheet = part.sheet === undefined ? home : this.#book.sheet(part.sheet), box = sheet === undefined ? undefined : boxOfReference(sheet, part)
      if (sheet === undefined || box === undefined) return ['gone']
      let typed = 0, worked = 0
      if (part.shape === 'cell' || part.shape === 'range') eachFilled(sheet, { ...box, toRow: Math.min(box.toRow, box.fromRow + mostInputs) }, (its) => { if (its.formula !== undefined) worked++; else if (typeof its.typed === 'number') typed++ })
      return [[sizeOf(box), typed, worked, this.#origins(sheet, box)]]
    })
  }
  #origins(sheet: SheetReader, box: Box): readonly string[] {
    return this.#cited.flatMap(({ at, says }) => {
      const known = this.#places.has(at) ? this.#places.get(at) : spotIn(this.#book, at)
      this.#places.set(at, known)
      return known !== undefined && known.sheet.id === sheet.id && contains(box, known.box) ? [says] : []
    })
  }
}
export const markOf = (book: WorkbookReader, place: Place): string | undefined => new Marks(book).of(place)
