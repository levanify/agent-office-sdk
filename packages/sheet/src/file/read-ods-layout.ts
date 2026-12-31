import { Schema } from 'effect'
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
  mostLines = 100_000,
  mostMerges = 200_000,
  mostSizes = 2_000_000,
  mostMergedColumns = 4_000_000
const lineOf = (size: number | undefined, hidden: boolean): LineSize =>
  Schema.decodeUnknownSync(LineSize)({
    ...(size === undefined ? {} : { size: Schema.decodeUnknownSync(Amount)(size) }),
    hidden,
    level: Schema.decodeUnknownSync(Amount)(0),
    folded: false,
  })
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
export interface SizedRun {
  readonly from: number
  readonly to: number
  readonly line: string | undefined
  readonly hidden: boolean
}
export class OdsLayout {
  readonly #sheet: Sheet
  readonly #lines: ReadLines
  readonly #room: OdsRoom
  readonly #merges: Box[] = []
  #hides = false
  readonly #takenTo = new Map<number, number>()
  constructor(sheet: Sheet, lines: ReadLines, room: OdsRoom) {
    this.#sheet = sheet
    this.#lines = lines
    this.#room = room
  }
  get hides(): boolean {
    return this.#hides
  }
  columns(runs: readonly SizedRun[]): void {
    const sized = runs.map(({ from, to, line, hidden }) => ({
        from,
        to: Math.min(to, mostColumns),
        size: this.#lines.sizeOf('column', line),
        hidden,
      })),
      rest = sized.find((run) => run.to - run.from >= wholeSheet)?.size,
      standard = rest ?? usualWidth
    if (rest !== undefined) this.#sheet.putPart('standardWidth', Schema.decodeUnknownSync(Amount)(standard))
    this.#hides ||= sized.some((run) => run.hidden)
    for (const { from, to, size, hidden } of sized)
      if (hidden || (size !== undefined && size !== standard)) {
        this.#room.sizes(to - from + 1)
        const own = lineOf(size, hidden)
        for (let at = from; at <= to; at++) this.#sheet.putColumnSize(columnKey(at), own)
      }
  }
  row({ from, to, line, hidden }: SizedRun): 'kept' | 'shown' {
    const size = this.#lines.sizeOf('row', line)
    this.#hides ||= hidden
    if (size === undefined && !hidden) return 'kept'
    if (to - from >= mostLines) return hidden ? 'shown' : 'kept'
    this.#room.sizes(to - from + 1)
    const own = lineOf(size, hidden)
    for (let at = from; at <= to; at++) this.#sheet.putRowSize(rowKey(at), own)
    return 'kept'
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
