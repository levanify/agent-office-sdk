import { z } from 'zod'
import { forms, giving, taking, word, writes } from '../define/action.ts'
import { answer, basis, callId, dependents, id, outcome, taken } from '../define/fields.ts'

export const undo = writes({
  role: 'commenter',
  does: 'Take back a change, or everything one request did',
  input: taking({ of: z.array(id).min(1).max(100).describe('Our IDs of changes, or of one request, from a reply or the history'), changeId: callId, ...basis }),
  reply: giving({ status: word(['done', 'waiting_for_approval', 'needs_review']), ...taken, approvalUrl: z.string().optional(), reviewUrl: z.string().optional(), dependents, ...answer }).meta(forms('status', { ...outcome, needs_review: ['reviewUrl'] }, ['dependents?'])),
})
