import type { Frame } from '@office/draw'
import type { Box } from '../model/address.ts'
import { checkboxAt, checkboxFrame } from './checkbox-here.ts'
import { buttonFrame, listFrame } from './grid-paint.ts'
import { wholeMerges } from './ground.ts'
import { groupsIn, type Group } from './head-paint.ts'
import type { Hit, Panes } from './panes.ts'
import { edgeAt, inside } from './reshaping.ts'
import type { SheetView } from './sheet-view.ts'
import { boxOfPick, currentPick, type Spot } from './states/choosing.ts'
import type { Edge } from './states/dragging.ts'
import { fieldOf } from './states/sheet-editor.ts'

export interface Point {
  readonly x: number
  readonly y: number
}
export type Grip =
  | { readonly kind: 'fill' }
  | { readonly kind: 'move' }
  | { readonly kind: 'button' }
  | { readonly kind: 'list' }
  | { readonly kind: 'checkbox' }
  | { readonly kind: 'object'; readonly id: string; readonly edge: Edge }
  | { readonly kind: 'group'; readonly group: Group; readonly of: 'rows' | 'columns' }
  | { readonly kind: 'plain' }
const inFrame = ({ x, y }: Point, f: Frame, more = 0): boolean =>
  x >= f.x - more && x <= f.x + f.width + more && y >= f.y - more && y <= f.y + f.height + more
export const oneBox = ({ row, column }: Spot): Box => ({
  fromRow: row,
  toRow: row,
  fromColumn: column,
  toColumn: column,
})

export function gripAt(view: SheetView, at: Point, hit: Hit): Grip {
  const { panes, state, ground } = view
  if (panes === undefined) return { kind: 'plain' }
  if (hit.kind === 'groups') {
    const group = groupsIn(view, hit.of, Math.max(1, hit.line - 1), hit.line).find(
      (g) => g.level === hit.level && (g.to + 1 === hit.line || (hit.line >= g.from && hit.line <= g.to)),
    )
    return group === undefined ? { kind: 'plain' } : { kind: 'group', group, of: hit.of }
  }
  if (hit.kind !== 'cell') return { kind: 'plain' }
  const placed = [...view.measured().marks.drawings].reverse().find((d) => {
    const f = onScreen(panes, d.frame, hit.spot)
    return inFrame(at, f, view.drawing === d.drawing.id ? 5 : 0)
  })
  if (placed !== undefined) {
    const f = onScreen(panes, placed.frame, hit.spot)
    return {
      kind: 'object',
      id: placed.drawing.id,
      edge: view.canEdit && view.drawing === placed.drawing.id ? (edgeAt(f, at.x, at.y, 7) ?? inside) : inside,
    }
  }
  const button = view.measured().marks.filters.get(`${hit.spot.row}:${hit.spot.column}`),
    cell = view.frameOf(wholeMerges(ground, oneBox(hit.spot)))
  if (button !== undefined && cell !== undefined && inFrame(at, buttonFrame(cell))) return { kind: 'button' }
  if (!view.canEdit || fieldOf(state) !== undefined) return { kind: 'plain' }
  const checkbox = checkboxAt(view, hit.spot)
  if (checkbox !== undefined && cell !== undefined && inFrame(at, checkboxFrame(cell, checkbox), 1))
    return { kind: 'checkbox' }
  const active = view.frameOf(wholeMerges(ground, oneBox(state.choice.active)))
  if (active !== undefined && view.listAt(state.choice.active) !== undefined && inFrame(at, listFrame(active)))
    return { kind: 'list' }
  const pick = currentPick(state.choice),
    f =
      state.choice.picks.length === 1 && pick.whole !== 'sheet'
        ? view.frameOf(wholeMerges(ground, boxOfPick(pick)))
        : undefined
  if (f === undefined) return { kind: 'plain' }
  const corner = {
    x: pick.whole === 'rows' ? Math.max(f.x, panes.heads.x) + 4 : f.x + f.width,
    y: pick.whole === 'columns' ? Math.max(f.y, panes.heads.y) + 4 : f.y + f.height,
  }
  if (Math.abs(at.x - corner.x) <= 5 && Math.abs(at.y - corner.y) <= 5) return { kind: 'fill' }
  return inFrame(at, f, 2.5) && !inFrame(at, f, -2.5) ? { kind: 'move' } : { kind: 'plain' }
}
export function onScreen(panes: Panes, frame: Frame, near: Spot): Frame {
  const pane =
    panes.list.find(
      (p) => p.stillRows === near.row <= panes.still.rows && p.stillColumns === near.column <= panes.still.columns,
    ) ?? panes.list[0]
  return {
    x: (pane?.x ?? 0) + frame.x * panes.scale,
    y: (pane?.y ?? 0) + frame.y * panes.scale,
    width: frame.width * panes.scale,
    height: frame.height * panes.scale,
  }
}
