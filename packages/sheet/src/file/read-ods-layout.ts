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
  mostMerges = 200_000
const lineOf = (size: number): LineSize =>
  LineSize.parse({ size: Amount.parse(size), hidden: false, level: Amount.parse(0), folded: false })
interface Run {
  readonly from: number
  readonly to: number
  readonly line: string | undefined
}
export class OdsLayout {
  readonly #sheet: Sheet
  readonly #lines: ReadLines
  readonly #merges: Box[] = []
  readonly #takenTo = new Map<number, number>()
  constructor(sheet: Sheet, lines: ReadLines) {
    this.#sheet = sheet
    this.#lines = lines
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
      if (size !== standard) for (let at = from; at <= to; at++) this.#sheet.putColumnSize(columnKey(at), lineOf(size))
  }
  row(from: number, count: number, line: string | undefined): void {
    const size = this.#lines.sizeOf('row', line)
    if (size === undefined || count > wholeSheet) return
    for (let at = from; at < from + count; at++) this.#sheet.putRowSize(rowKey(at), lineOf(size))
  }
  merge({ name, attributes }: Element, row: number, column: number): void {
    const across = spanned(attributes['table:number-columns-spanned'], mostColumns - column + 1),
      down = spanned(attributes['table:number-rows-spanned'], mostRows - row + 1)
    if (name !== 'table:table-cell' || across * down === 1) return
    if (this.#merges.length === mostMerges) badOds('Too many merged cells')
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
