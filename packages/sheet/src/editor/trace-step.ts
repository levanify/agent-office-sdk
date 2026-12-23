import { expressionSteps } from '../read/expression-steps.ts'
import { columnLetters, quotedSheet } from '../model/address.ts'
import type { SheetId } from '../model/ids.ts'
import { typedIsHidden, wordsSeen } from './cell-words.ts'
import { keysOfSpot, spotOfKeys } from './choice-keys.ts'
import { saysState } from './explaining.ts'
import { groundOf } from './ground.ts'
import type { SheetView } from './sheet-view.ts'
import type { Spot, SpotKeys } from './states/choosing.ts'
import { inputsOf, tracedUsers, type Traced } from './tracing.ts'
import type { Reader } from './waiting-marks.ts'

export interface Step {
  readonly sheet: SheetId
  readonly at: SpotKeys
  readonly users: readonly Reader[] | undefined
  readonly version: number
}
export interface StepNow {
  readonly evaluation: ReturnType<typeof expressionSteps>
  readonly sheet: SheetId
  readonly at: Spot
  readonly address: string
  readonly formula: string
  readonly state: string | undefined
  readonly inputs: readonly Traced[]
  readonly users: readonly Traced[] | undefined
}
export const stepHere = (view: SheetView): Step => ({
  sheet: view.sheet.id,
  at: keysOfSpot(view.sheet, view.state.choice.active),
  users: undefined,
  version: view.host.view().version,
})
export function stepNow(view: SheetView, step: Step): StepNow | undefined {
  const { book } = view,
    sheet = book.sheet(step.sheet),
    at = sheet === undefined ? undefined : spotOfKeys(sheet, step.at)
  if (sheet === undefined || at === undefined) return undefined
  const formula = wordsSeen(book, sheet, at)
  return {
    evaluation: expressionSteps(book, { sheet, ...at }),
    sheet: sheet.id,
    at,
    address: `${quotedSheet(sheet.name)}!${columnLetters(at.column)}${at.row}`,
    formula: formula ?? typedIsHidden,
    state: saysState(groundOf(sheet).cellAt(at.row, at.column)),
    inputs: formula === undefined ? [] : inputsOf(book, sheet, at),
    users: step.users === undefined ? undefined : tracedUsers(book, sheet.id, step.users),
  }
}
