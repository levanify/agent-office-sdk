import { defineStates, type NonEmpty } from '@office/core'
import type { Box } from '../../model/address.ts'
import type { ColumnKey, RowKey } from '../../model/ids.ts'
import type { Whole } from '../../model/place.ts'

export interface Spot { readonly row: number; readonly column: number }
export interface Pick { readonly from: Spot; readonly to: Spot; readonly whole: Whole }
export interface Choice { readonly active: Spot; readonly picks: NonEmpty<Pick>; readonly current: number }
export interface SpotKeys { readonly row: RowKey | undefined; readonly column: ColumnKey | undefined }
export interface ChoiceKeys { readonly active: SpotKeys; readonly picks: NonEmpty<{ readonly from: SpotKeys; readonly to: SpotKeys; readonly pick: Pick }>; readonly current: number }
export type Choosing =
  | { readonly kind: 'pick'; readonly at: Spot; readonly to?: Spot; readonly whole?: Whole }
  | { readonly kind: 'add'; readonly at: Spot; readonly whole?: Whole }
  | { readonly kind: 'reach'; readonly to: Spot; readonly whole?: Whole }
  | { readonly kind: 'turn'; readonly active: Spot; readonly current: number }
  | { readonly kind: 'replace'; readonly choice: Choice }

export const sameSpot = (a: Spot, b: Spot): boolean => a.row === b.row && a.column === b.column
export const boxOfPick = ({ from, to }: Pick): Box => ({ fromRow: Math.min(from.row, to.row), toRow: Math.max(from.row, to.row), fromColumn: Math.min(from.column, to.column), toColumn: Math.max(from.column, to.column) })
export const currentPick = (choice: Choice): Pick => choice.picks[choice.current] ?? choice.picks[0]
export const isInside = (box: Box, at: Spot): boolean => at.row >= box.fromRow && at.row <= box.toRow && at.column >= box.fromColumn && at.column <= box.toColumn
export const isOneCell = (choice: Choice): boolean => choice.picks.length === 1 && choice.picks[0].whole === 'cells' && sameSpot(choice.picks[0].from, choice.picks[0].to)
const samePick = (a: Pick, b: Pick | undefined): boolean => b !== undefined && a.whole === b.whole && sameSpot(a.from, b.from) && sameSpot(a.to, b.to)
export const sameChoice = (a: Choice, b: Choice): boolean => sameSpot(a.active, b.active) && a.current === b.current && a.picks.length === b.picks.length && a.picks.every((pick, i) => samePick(pick, b.picks[i]))
export const oneCell = (at: Spot): Choice => ({ active: at, picks: [{ from: at, to: at, whole: 'cells' }], current: 0 })

function reach(choice: Choice, to: Spot, whole: Whole | undefined): Choice {
  const pick = currentPick(choice), next = { from: choice.active, to, whole: whole ?? pick.whole }, [first, ...rest] = choice.picks
  return choice.current === 0 ? { ...choice, picks: [next, ...rest] } : { ...choice, picks: [first, ...rest.map((p, i) => (i + 1 === choice.current ? next : p))] }
}
function next(choice: Choice, event: Choosing): Choice {
  switch (event.kind) {
    case 'pick': return { active: event.at, picks: [{ from: event.at, to: event.to ?? event.at, whole: event.whole ?? 'cells' }], current: 0 }
    case 'add': return { active: event.at, picks: [...choice.picks, { from: event.at, to: event.at, whole: event.whole ?? 'cells' }], current: choice.picks.length }
    case 'reach': return reach(choice, event.to, event.whole)
    case 'turn': return choice.picks[event.current] === undefined ? choice : { ...choice, active: event.active, current: event.current }
    case 'replace': return event.choice
  }
}
export const choosing = defineStates({
  name: 'choosing',
  start: oneCell,
  step: (choice: Choice, event: Choosing): Choice => { const after = next(choice, event); return sameChoice(choice, after) ? choice : after },
})
