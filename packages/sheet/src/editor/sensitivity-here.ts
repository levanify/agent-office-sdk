import { isRefusal } from '@office/core'
import { tableWith } from '../changing/sensitivity.ts'
import { columnLetters, quotedSheet, writeBox } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import type { Reference } from '../model/cell.ts'
import type { SheetView } from './sheet-view.ts'

export interface SensitivityHere { readonly at: string; readonly cells: string; readonly across: string; readonly down: string }
export function sensitivityAt(view: SheetView): SensitivityHere | undefined {
  const { sheet, state: { choice: { active } } } = view, row = sheet.rows.keyAt(active.row), column = sheet.columns.keyAt(active.column), old = row === undefined || column === undefined ? undefined : tableWith(sheet, { row, column })
  if (old === undefined || isRefusal(old)) return undefined
  const { box, inputs } = old, said = (input: Reference | undefined): string => { const at = input === undefined ? undefined : boxIn(sheet, input.area); return at === undefined ? '' : writeBox(at) }
  return { at: `${quotedSheet(sheet.name)}!${columnLetters(active.column)}${active.row}`, cells: writeBox({ ...box, fromRow: box.fromRow - 1, fromColumn: box.fromColumn - 1 }), across: said(inputs.row), down: said(inputs.column) }
}
