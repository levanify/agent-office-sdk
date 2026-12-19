import { session } from '../store/session.ts'
import type { Transaction } from '../store/together/transaction.ts'

export type Addresses = 'shown' | 'shown on our page' | 'hidden'
export async function addressesFor(tx: Transaction, sessionId: string): Promise<Addresses> {
  const its = await tx.one(session.one, { id: sessionId })
  if (its === undefined || its.signed) return 'hidden'
  return its.kind === 'web' ? 'shown' : 'shown on our page'
}
