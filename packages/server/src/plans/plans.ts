import { plan } from '../store/plan.ts'
import type { Transaction } from '../store/together/transaction.ts'
import type { SendLetter } from './letters.ts'

export interface Plan {
  readonly name: string
  readonly files: number | null
  readonly people: number | null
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
export const beginTrial = ({ trial: { days, ...its } }: PlanOptions, now: () => Date) => async (tx: Transaction, organisation: string): Promise<void> => {
  await tx.tell(plan.put, { organisation, ...its, waits: true, endsAt: new Date(now().getTime() + days * day) })
}
