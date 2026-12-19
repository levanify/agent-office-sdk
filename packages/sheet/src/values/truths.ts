import type { ErrorValue } from '../model/cell.ts'
import type { Desk } from './desk.ts'
import { toTruth } from './reading.ts'
import { eachValue } from './totals.ts'
import { failures, isFailure, type Value } from './value.ts'

export interface Truths { readonly yes: number; readonly no: number }
export function truthsIn(desk: Desk, inputs: readonly Value[]): Truths | ErrorValue {
  let yes = 0, no = 0
  for (const input of inputs) {
    const problem = eachValue(desk, input, (value, inside) => {
      if (isFailure(value)) return value
      if (inside && (value === null || typeof value === 'string')) return undefined
      const truth = toTruth(value)
      if (typeof truth !== 'boolean') return desk.legacyTextArguments ? truth : undefined
      if (truth) yes++; else no++
      return undefined
    })
    if (problem !== undefined) return problem
  }
  return yes + no === 0 ? failures.value : { yes, no }
}
