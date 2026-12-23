import type { KeyboardEvent } from 'react'
import type { Frame } from '@office/draw'
import { shownValue } from '../model/cell.ts'
import { checkboxState, type CheckboxState, type CheckboxValue } from '../model/checkbox-state.ts'
import { gridColours as colours } from './grid-colours.data.ts'
import { boxAt, overlapping } from './ground.ts'
import { frameInPane, type Pane, type Panes } from './panes.ts'
import { setCells } from './raw-edits.ts'
import type { SheetView } from './sheet-view.ts'
import type { Spot } from './states/choosing.ts'
import { fieldOf, questionShown } from './states/sheet-editor.ts'

export interface CheckboxHere {
  readonly state: Exclude<CheckboxState, 'invalid'>
  readonly next: CheckboxValue
  readonly inset: number
}
export function checkboxAt(view: SheetView, spot: Spot): CheckboxHere | undefined {
  const pair = view.listAt(spot)?.checkbox,
    cell = view.ground.cellAt(spot.row, spot.column)
  if (pair === undefined || cell?.formula !== undefined || cell?.spilledFrom !== undefined) return undefined
  const value = shownValue(cell),
    state = checkboxState(pair, value)
  return state === 'invalid'
    ? undefined
    : {
        state,
        next: state === 'checked' ? pair.unchecked : pair.checked,
        inset: typeof value === 'boolean' ? 1 : typeof value === 'number' ? 4 : -5,
      }
}
export function turnCheckbox(view: SheetView, spot: Spot): boolean {
  const here = view.canEdit ? checkboxAt(view, spot) : undefined
  if (here === undefined) return false
  const { next } = here,
    at = view.addressOf({ from: spot, to: spot, whole: 'cells' })
  view.edit([setCells(at, [[typeof next === 'string' ? { kind: 'text', text: next } : next]])], 'Toggle checkbox')
  return true
}
export function spaceTurnsCheckbox(view: SheetView, event: KeyboardEvent<HTMLTextAreaElement>): boolean {
  const { state } = view,
    plain = event.key === ' ' && !event.ctrlKey && !event.metaKey && !event.shiftKey && !event.altKey,
    busy =
      event.nativeEvent.isComposing ||
      questionShown(state) !== undefined ||
      fieldOf(state) !== undefined ||
      state.doing.kind === 'dragging' ||
      view.drawing !== undefined
  if (!plain || busy || !turnCheckbox(view, state.choice.active)) return false
  event.preventDefault()
  event.stopPropagation()
  return true
}
const size = 13
export const checkboxFrame = (cell: Frame, { inset }: CheckboxHere): Frame => ({
  x: inset > 0 ? cell.x + inset : cell.x + cell.width - size + inset,
  y: cell.y + Math.max(1, cell.height - size - 4),
  width: size,
  height: size,
})
export function paintCheckboxes(
  context: CanvasRenderingContext2D,
  view: SheetView,
  panes: Panes,
  { seen, ...pane }: Pane,
): void {
  const { marks, ground } = view.measured()
  for (const { rule, boxes } of marks.lists)
    for (const box of rule.checkbox === undefined ? [] : boxes.filter((one) => overlapping(one, seen)))
      for (let row = Math.max(box.fromRow, seen.fromRow); row <= Math.min(box.toRow, seen.toRow); row++)
        for (
          let column = Math.max(box.fromColumn, seen.fromColumn);
          column <= Math.min(box.toColumn, seen.toColumn);
          column++
        ) {
          const whole = boxAt(ground, { row, column }),
            here = checkboxAt(view, { row, column })
          if (here === undefined || whole.fromRow !== row || whole.fromColumn !== column) continue
          if (!ground.shownRow(row) || !ground.shownColumn(column)) continue
          paintCheckbox(context, checkboxFrame(frameInPane(panes, { seen, ...pane }, whole), here), here.state)
        }
}
function paintCheckbox(context: CanvasRenderingContext2D, frame: Frame, state: CheckboxHere['state']): void {
  const x = Math.round(frame.x) + 0.5,
    y = Math.round(frame.y) + 0.5,
    on = state === 'checked'
  context.fillStyle = on ? colours.accent : colours.button
  context.fillRect(x, y, size - 1, size - 1)
  context.strokeStyle = on ? colours.accent : state === 'blank' ? colours.buttonLine : colours.buttonInk
  context.lineWidth = 1
  context.strokeRect(x, y, size - 1, size - 1)
  if (state === 'unchecked') return
  context.strokeStyle = on ? colours.button : colours.buttonInk
  context.lineWidth = 1.5
  context.beginPath()
  if (on) {
    context.moveTo(x + 2.5, y + 6.5)
    context.lineTo(x + 5, y + 9)
    context.lineTo(x + 9.5, y + 3.5)
  } else {
    context.moveTo(x + 3, y + 6)
    context.lineTo(x + 9, y + 6)
  }
  context.stroke()
}
