import { DateTime, Effect } from 'effect'
import type { DatabaseTrouble } from '../store/db/trouble.ts'
import { plan } from '../store/plan.ts'
import type { Transaction } from '../store/together/transaction.ts'
import type { SendLetter } from './letters.ts'

export interface Plan {
  readonly name: string
  readonly files: number | null
  readonly agentWork: number | null
  readonly requests: number | null
}
export interface Payment {
  readonly planOf: (organisation: string, signal: AbortSignal) => Promise<Plan | undefined>
  readonly close: (organisation: string, signal: AbortSignal) => Promise<void>
}
export interface PlanOptions {
  readonly trial: Plan & { readonly days: number }
  readonly agentWorkOfAllTrials?: number
  readonly payment?: Payment
  readonly secondsForAnAnswer?: number
  readonly letters?: SendLetter
}
const day = 86_400_000
export const beginTrial =
  ({ trial: { days, ...its } }: PlanOptions, now: () => Date) =>
  (tx: Transaction): Effect.Effect<void, DatabaseTrouble> =>
    Effect.gen(function* () {
      yield* tx.tell(plan.begin, {
        ...its,
        waits: true,
        endsAt: DateTime.toDateUtc(DateTime.makeUnsafe(now().getTime() + days * day)),
      })
    })
