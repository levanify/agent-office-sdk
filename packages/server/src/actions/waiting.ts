import { refuse, type ActionName, type Refusal } from '@office/core'
import { approval } from '../store/approval.ts'
import type { Work } from '../artifacts/keeper.ts'
import { addressToApprove } from './address.ts'
import type { Answer, Call, Did } from './handler.ts'

const blanks = (name: ActionName, input: unknown): Answer['body'] => {
  if (name === 'edit') return { moved: 0, changes: [], alsoChanged: [], errors: [] }
  if (name === 'create') { const given = typeof input === 'object' && input !== null ? { ...input } : {}; return { type: 'type' in given ? given.type : 'document', in: 'in' in given ? given.in : 'My files', existed: false } }
  return {}
}
export const waitingFor = (call: Call, id: string, name: ActionName, input: unknown): Answer['body'] => ({ status: 'waiting_for_approval', approvalUrl: addressToApprove(call.desk.origin, id), ...blanks(name, input) })
export async function waitingAgain(work: Work, call: Call, id: string, name: ActionName, input: unknown, done: (did: Did) => Promise<Answer | Refusal>): Promise<Answer | Refusal> {
  const its = await work.tx.one(approval.one, { id })
  if (its === undefined) return refuse('not_found', 'This approval is not here any more')
  switch (its.state) {
    case 'approved': return done(its.did ?? {})
    case 'waiting': return { body: waitingFor(call, id, name, input) }
    case 'withdrawn': return refuse('request_closed', 'The request was taken back before a person said yes, so nothing was done')
    case 'declined': return refuse('not_allowed', 'The person said no')
    case 'expired': return refuse('not_allowed', 'Nobody said yes within 24 hours. Ask again')
  }
}
