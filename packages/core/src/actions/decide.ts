import { z } from 'zod'
import { forms, giving, personOnly, taking, word } from '../define/action.ts'
import { answer, basis, callId, id, outcome, taken } from '../define/fields.ts'

export const decide = personOnly({
  role: 'viewer',
  does: 'Approve a request, or choose a number in a review. An agent can suggest a choice in a review, and only a person decides',
  input: taking({ id, item: id, choice: z.string().max(200), why: z.string().max(1_000).optional().describe('Why an agent suggests this. The person reads it'), changeId: callId, ...basis }),
  reply: giving({ status: word(['done', 'waiting_for_approval', 'suggested']), ...taken, approvalUrl: z.string().optional(), reviewUrl: z.string().optional(), ...answer }).meta(forms('status', { ...outcome, suggested: ['reviewUrl'] })),
})
