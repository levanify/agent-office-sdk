import { defineStates } from '@office/core'

export interface Point { readonly x: number; readonly y: number }
export const corners = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'] as const
export type Corner = (typeof corners)[number]
export type Held =
  | { readonly kind: 'move' }
  | { readonly kind: 'size'; readonly corner: Corner }
  | { readonly kind: 'turn' }
  | { readonly kind: 'end'; readonly end: 'start' | 'end' }
  | { readonly kind: 'around' }
  | { readonly kind: 'draw'; readonly what: string }
  | { readonly kind: 'crop'; readonly corner: Corner }
  | { readonly kind: 'cells'; readonly table: string }
  | { readonly kind: 'line'; readonly table: string; readonly of: 'rows' | 'columns'; readonly index: number }
export interface Keys { readonly keep: boolean; readonly centred: boolean; readonly free: boolean }
export interface Dragging extends Keys { readonly held: Held; readonly from: Point; readonly to: Point; readonly began: boolean }
export interface DraggingEvent extends Keys { readonly to: Point; readonly slack: number }

export const noKeys = { keep: false, centred: false, free: false } as const
export const dragging = defineStates({
  name: 'dragging',
  start: ({ held, from }: { readonly held: Held; readonly from: Point }): Dragging => ({ held, from, to: from, began: false, ...noKeys }),
  step: (drag: Dragging, { to, slack, keep, centred, free }: DraggingEvent): Dragging => {
    const x = to.x - drag.from.x, y = to.y - drag.from.y, began = drag.began || x * x + y * y >= slack * slack
    return began === drag.began && to.x === drag.to.x && to.y === drag.to.y && keep === drag.keep && centred === drag.centred && free === drag.free ? drag : { ...drag, to, keep, centred, free, began }
  },
})
