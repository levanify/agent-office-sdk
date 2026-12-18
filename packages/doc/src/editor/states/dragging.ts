import { defineStates } from '@office/core'

export interface Box { readonly x: number; readonly y: number; readonly width: number; readonly height: number }
export interface Grip { readonly across: -1 | 0 | 1; readonly down: -1 | 0 | 1 }
export type Dragging =
  | { readonly kind: 'size'; readonly picture: string; readonly page: number; readonly grip: Grip; readonly was: Box; readonly from: { readonly x: number; readonly y: number }; readonly now: Box }
  | { readonly kind: 'move'; readonly picture: string; readonly page: number; readonly was: Box; readonly from: { readonly x: number; readonly y: number }; readonly now: Box }
  | { readonly kind: 'column'; readonly table: string; readonly page: number; readonly column: number; readonly widths: readonly number[]; readonly room: number; readonly from: number; readonly by: number }
export type DraggingEvent = { readonly kind: 'to'; readonly x: number; readonly y: number; readonly free?: boolean }
const least = 8, leastColumn = 18

function sized({ was, grip, from }: Extract<Dragging, { readonly kind: 'size' }>, x: number, y: number, free: boolean): Box {
  const wide = Math.max(least, was.width + grip.across * (x - from.x)), high = Math.max(least, was.height + grip.down * (y - from.y)), corner = grip.across !== 0 && grip.down !== 0
  const scale = Math.max(wide / was.width, high / was.height), width = corner && !free ? was.width * scale : wide, height = corner && !free ? was.height * scale : high
  return { x: grip.across < 0 ? was.x + was.width - width : was.x, y: grip.down < 0 ? was.y + was.height - height : was.y, width, height }
}
export const dragging = defineStates({
  name: 'dragging',
  start: (drag: Dragging): Dragging => drag,
  step: (s: Dragging, event: DraggingEvent): Dragging => {
    if (s.kind === 'size') return { ...s, now: sized(s, event.x, event.y, event.free === true) }
    if (s.kind === 'move') return { ...s, now: { ...s.was, x: s.was.x + event.x - s.from.x, y: s.was.y + event.y - s.from.y } }
    const own = s.widths[s.column] ?? 0, next = s.widths[s.column + 1], wanted = event.x - s.from
    return { ...s, by: Math.max(leastColumn - own, next === undefined ? Math.min(wanted, Math.max(0, s.room - s.widths.reduce((sum, w) => sum + w, 0))) : Math.min(wanted, next - leastColumn)) }
  },
})
export function widthsAfter({ widths, column, by }: Extract<Dragging, { readonly kind: 'column' }>): readonly number[] {
  return widths.map((w, i) => Math.round((i === column ? w + by : i === column + 1 ? w - by : w) * 20) / 20)
}
