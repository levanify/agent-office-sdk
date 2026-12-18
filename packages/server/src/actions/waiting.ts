import { refuse, type Refusal } from '@office/core'
import { approval } from '../store/approval.ts'
import type { Work } from '../artifacts/keeper.ts'
import type { Answer, Call, Did } from './handler.ts'

export async function waitingAgain(work: Work, call: Call, id: string, done: (did: Did) => Promise<Answer | Refusal>): Promise<Answer | Refusal> {
  const its = await work.tx.one(approval.one, { id })
  if (its === undefined) return refuse('not_found', 'This approval is not here any more')
  if (its.state === 'approved') return done(its.did ?? {})
  if (its.state === 'waiting') return { body: { status: 'waiting_for_approval', approvalUrl: `${call.desk.origin}/approve/${id}`, moved: 0, changes: [], alsoChanged: [], errors: [] } }
  return refuse('not_allowed', its.state === 'declined' ? 'The person said no' : 'Nobody said yes within 24 hours. Ask again')
}
