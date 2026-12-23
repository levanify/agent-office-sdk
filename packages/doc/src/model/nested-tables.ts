import { isRefusal, refuse } from '@office/core'
import { elementsOf, type Element } from '@office/ooxml'
import { isEmptyParagraph } from './block-steps.ts'
import { describeCell } from './cell-span.ts'
import type { DocReader } from './doc.ts'
import { flowing, rowsOf, cellsOf } from './flow.ts'
import { found, seatBefore, type Invalid, type Seat } from './targets.ts'
import { idOf } from './tree.ts'

export function cellSeat(doc: DocReader, address: string): Seat | Invalid {
  const target = found(doc, address)
  if (isRefusal(target)) return target
  const cell = describeCell(doc, target.id)
  if (
    cell === undefined ||
    target.spot.inside !== undefined ||
    target.spot.words !== undefined ||
    target.spot.drawing !== undefined
  )
    return refuse('invalid', 'Name the cell that should hold the table')
  const letters = /[!,/ ]([A-Z]+[0-9]+)$/i.exec(address.trim())?.[1]
  if (letters !== undefined && letters.toUpperCase() !== cell.anchor)
    return refuse('invalid', 'Name the start of the merged cell at ' + cell.anchor)
  const last = elementsOf(target.element).findLast((e) => idOf(e) !== undefined)
  const after = last === undefined ? undefined : idOf(last)
  if (after === undefined) return refuse('invalid', 'This cell has no block to insert beside')
  return last !== undefined && isEmptyParagraph(last) ? seatBefore(doc, after) : { inside: target.id, after }
}
const levels = 32
function tooDeep(table: Element, left: number): boolean {
  if (left < 1) return true
  for (const row of rowsOf(table))
    for (const cell of cellsOf(row))
      for (const child of flowing(elementsOf(cell))) {
        if (child.name === 'w:tbl' && tooDeep(child, left - 1)) return true
      }
  return false
}
export function tableDepth(doc: DocReader, seat: Seat, moved?: readonly Element[]): Invalid | undefined {
  const above =
    doc
      .storyOf(seat.inside)
      ?.pathTo(seat.inside)
      .filter((e) => e.name === 'w:tbl').length ?? 0
  if (above === 0) return undefined
  const exceeds =
    moved === undefined ? above >= levels : moved.some((e) => e.name === 'w:tbl' && tooDeep(e, levels - above))
  return exceeds ? refuse('invalid', 'Keep new tables within ' + levels + ' table levels') : undefined
}
