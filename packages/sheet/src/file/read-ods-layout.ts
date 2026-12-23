import { Amount } from '@office/core'
import type { Element } from '@office/ooxml'
import type { Box } from '../model/address.ts'
import { columnKey, mostColumns, mostRows, rowKey } from '../model/ids.ts'
import { LineSize } from '../model/sheet-parts.ts'
import type { Sheet } from '../model/workbook.ts'
import type { ReadLines } from './ods-lines.ts'
import { badOds } from './ods-package.ts'
import { areaOf } from './places.ts'

const usualWidth = 8.43,
  wholeSheet = 1_000,
  mostMerges = 200_000,
  mostSizes = 400_000,
  mostMergedColumns = 4_000_000
const lineOf = (size: number): LineSize =>
  LineSize.parse({ size: Amount.parse(size), hidden: false, level: Amount.parse(0), folded: false })
export class OdsRoom {
  #sizes = mostSizes
  #merged = mostMergedColumns
  sizes(count: number): void {
    this.#sizes -= count
    if (this.#sizes < 0) badOds('Too many row heights and column widths')
  }
  merged(columns: number): void {
    this.#merged -= columns
    if (this.#merged < 0) badOds('The merged cells cover too many columns')
  }
}
interface Run {
  readonly from: number
  readonly to: number
  readonly line: string | undefined
}
export class OdsLayout {
  readonly #sheet: Sheet
  readonly #lines: ReadLines
  readonly #room: OdsRoom
  readonly #merges: Box[] = []
  readonly #takenTo = new Map<number, number>()
  constructor(sheet: Sheet, lines: ReadLines, room: OdsRoom) {
    this.#sheet = sheet
    this.#lines = lines
    this.#room = room
  }
  columns(runs: readonly Run[]): void {
    const sized = runs.flatMap(({ from, to, line }) => {
        const size = this.#lines.sizeOf('column', line)
        return size === undefined ? [] : [{ from, to: Math.min(to, mostColumns), size }]
      }),
      rest = sized.find((run) => run.to - run.from >= wholeSheet),
      standard = rest?.size ?? usualWidth
    if (rest !== undefined) this.#sheet.putPart('standardWidth', Amount.parse(standard))
    for (const { from, to, size } of sized)
      if (size !== standard) {
        this.#room.sizes(to - from + 1)
        for (let at = from; at <= to; at++) this.#sheet.putColumnSize(columnKey(at), lineOf(size))
      }
  }
  row(from: number, count: number, line: string | undefined): void {
    const size = this.#lines.sizeOf('row', line)
    if (size === undefined || count > wholeSheet) return
    this.#room.sizes(count)
    for (let at = from; at < from + count; at++) this.#sheet.putRowSize(rowKey(at), lineOf(size))
  }
  merge({ name, attributes }: Element, row: number, column: number): void {
    const across = spanned(attributes['table:number-columns-spanned'], mostColumns - column + 1),
      down = spanned(attributes['table:number-rows-spanned'], mostRows - row + 1)
    if (name !== 'table:table-cell' || across * down === 1) return
    if (this.#merges.length === mostMerges) badOds('Too many merged cells')
    this.#room.merged(across)
    for (let at = column; at < column + across; at++) {
      if ((this.#takenTo.get(at) ?? 0) >= row) badOds('Merged cells overlap')
      this.#takenTo.set(at, row + down - 1)
    }
    this.#merges.push({ fromRow: row, fromColumn: column, toRow: row + down - 1, toColumn: column + across - 1 })
  }
  finish(): void {
    if (this.#merges.length > 0) this.#sheet.putPart('merges', this.#merges.map(areaOf))
  }
}
function spanned(text: string | undefined, most: number): number {
  const count = Number(text ?? 1)
  return Number.isInteger(count) && count >= 1 && count <= most ? count : badOds('Merged cells leave the sheet')
}
