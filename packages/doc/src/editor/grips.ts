import type { Frame } from '@office/draw'
import type { Grip } from './states/dragging.ts'

export interface GripHere extends Grip { readonly x: number; readonly y: number; readonly cursor: string }
const all = [[-1, -1, 'nwse-resize'], [0, -1, 'ns-resize'], [1, -1, 'nesw-resize'], [1, 0, 'ew-resize'], [1, 1, 'nwse-resize'], [0, 1, 'ns-resize'], [-1, 1, 'nesw-resize'], [-1, 0, 'ew-resize']] as const
export const gripsOf = ({ x, y, width, height }: Frame): readonly GripHere[] => all.map(([across, down, cursor]) => ({ across, down, cursor, x: x + width * (across + 1) / 2, y: y + height * (down + 1) / 2 }))
export const gripAt = (frame: Frame, at: { readonly x: number; readonly y: number }, reach: number): GripHere | undefined => gripsOf(frame).find((g) => Math.abs(g.x - at.x) <= reach && Math.abs(g.y - at.y) <= reach)
