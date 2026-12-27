import type { Scalar } from '../model/cell.ts'
import type { State } from './cell-node.ts'
import type { Before } from './saved-answers.ts'

type Kept = readonly [State, Scalar]
export function openedForExcel(was: Before, isTable: boolean, isOnlyDoubted: () => boolean): Kept {
  if (was.state === 'none') return ['missing', null]
  if (isOnlyDoubted()) return ['saved', was.value]
  return [was.state === 'calculated' && !isTable ? 'saved' : was.state, was.value]
}
export const openedUntold = ({ state, value }: Before): Kept => [
  state === 'saved' || state === 'calculated' ? 'may_be_old' : state,
  value,
]
