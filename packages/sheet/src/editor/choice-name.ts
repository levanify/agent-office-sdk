import { writeBox } from '../model/address.ts'
import type { SheetView } from './sheet-view.ts'
import { boxOfPick, currentPick } from './states/choosing.ts'

export function nameOfChoice(view: SheetView): string {
  const pick = currentPick(view.state.choice), box = boxOfPick(pick), { active } = view.state.choice, { doing } = view.state
  const named = view.names.nameOf(view.sheet.id, box)
  if (named !== undefined) return named
  if (doing.kind === 'dragging' && pick.whole === 'cells') return `${box.toRow - box.fromRow + 1}R × ${box.toColumn - box.fromColumn + 1}C`
  return pick.whole === 'rows' || pick.whole === 'columns' ? writeBox(box, pick.whole) : writeBox({ fromRow: active.row, toRow: active.row, fromColumn: active.column, toColumn: active.column })
}
