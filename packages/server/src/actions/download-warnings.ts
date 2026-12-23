import type { Doubt } from '../artifacts/doubt-list.ts'
import type { NotCurrent } from '../artifacts/served-type.ts'

export const doubtOf = ({ place, state, lastKnown, formulaRemoved, confirmable }: NotCurrent): Doubt => ({
  place,
  state,
  ...(confirmable === true ? { confirmable } : {}),
  ...(lastKnown === undefined ? {} : { lastKnown }),
  ...(formulaRemoved === true ? { formulaRemoved } : {}),
})

export interface Inspection {
  readonly scope: string
  readonly expires: number
  readonly warnings: readonly Doubt[]
  readonly body: Readonly<Record<string, unknown>>
}
export const pageOf = (key: string, { body, warnings }: Inspection, from: number, limit: number) => ({
  body: {
    ...body,
    notCurrent: warnings.slice(from, from + limit),
    ...(from + limit < warnings.length ? { next: `${key}:${from + limit}` } : {}),
  },
})
