import { defineStates } from '@office/core'
import type { Box } from '../../model/address.ts'
import { sameSpot, type Spot } from './choosing.ts'

export interface Edge { readonly x: -1 | 0 | 1; readonly y: -1 | 0 | 1 }
export type Dragging =
  | { readonly kind: 'select'; readonly from: Spot; readonly to: Spot }
  | { readonly kind: 'fill'; readonly of: Box; readonly to: Spot }
  | { readonly kind: 'move'; readonly of: Box; readonly from: Spot; readonly to: Spot; readonly copy: boolean }
  | { readonly kind: 'size'; readonly of: 'rows' | 'columns'; readonly line: number; readonly began: number; readonly now: number; readonly size: number }
  | { readonly kind: 'object'; readonly id: string; readonly began: Spot; readonly now: Spot; readonly edge: Edge; readonly keep: boolean }
export type DraggingEvent =
  | { readonly kind: 'over'; readonly spot: Spot; readonly copy?: boolean; readonly keep?: boolean }
  | { readonly kind: 'along'; readonly now: number }

export function fillBox({ of, to }: Extract<Dragging, { readonly kind: 'fill' }>): { readonly box: Box; readonly way: 'down' | 'up' | 'right' | 'left' } | undefined {
  const down = to.row - of.toRow, up = of.fromRow - to.row, right = to.column - of.toColumn, left = of.fromColumn - to.column, most = Math.max(down, up, right, left)
  if (most <= 0) return undefined
  if (most === down) return { box: { ...of, fromRow: of.toRow + 1, toRow: to.row }, way: 'down' }
  if (most === up) return { box: { ...of, fromRow: to.row, toRow: of.fromRow - 1 }, way: 'up' }
  if (most === right) return { box: { ...of, fromColumn: of.toColumn + 1, toColumn: to.column }, way: 'right' }
  return { box: { ...of, fromColumn: to.column, toColumn: of.fromColumn - 1 }, way: 'left' }
}
export function movedBox({ of, from, to }: Extract<Dragging, { readonly kind: 'move' }>): Box {
  const down = Math.max(to.row - from.row, 1 - of.fromRow), right = Math.max(to.column - from.column, 1 - of.fromColumn)
  return { fromRow: of.fromRow + down, toRow: of.toRow + down, fromColumn: of.fromColumn + right, toColumn: of.toColumn + right }
}
export const sizedTo = ({ began, now, size }: Extract<Dragging, { readonly kind: 'size' }>): number => Math.max(0, size + now - began)

export const dragging = defineStates({
  name: 'dragging',
  start: (drag: Dragging): Dragging => drag,
  step: (drag: Dragging, event: DraggingEvent): Dragging => {
    if (event.kind === 'along') return drag.kind === 'size' && drag.now !== event.now ? { ...drag, now: event.now } : drag
    switch (drag.kind) {
      case 'size': return drag
      case 'object': return sameSpot(drag.now, event.spot) && drag.keep === (event.keep ?? false) ? drag : { ...drag, now: event.spot, keep: event.keep ?? false }
      case 'move': return sameSpot(drag.to, event.spot) && drag.copy === (event.copy ?? false) ? drag : { ...drag, to: event.spot, copy: event.copy ?? false }
      case 'select': case 'fill': return sameSpot(drag.to, event.spot) ? drag : { ...drag, to: event.spot }
    }
  },
})
