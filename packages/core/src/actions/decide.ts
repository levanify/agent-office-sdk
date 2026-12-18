import { z } from 'zod'
import { forms, giving, personOnly, taking, word } from '../define/action.ts'
import { answer, basis, callId, id, outcome, taken } from '../define/fields.ts'

export const decide = personOnly({
  role: 'viewer',
  does: 'Approve a request, or choose a number in a review. An agent only suggests a choice, until a person hands it that review',
  input: taking({ id, item: id.describe('The item of the review, or the same ID again for an approval or a whole review'), choice: z.string().max(200).describe('One of the choices shown. An agent may also say cannot_tell. For a whole review, a person sends agent to hand it over, or person to take it back'), why: z.string().max(1_000).optional().describe('Why an agent chooses this. The person reads it. Needed when the agent decides'), changeId: callId, ...basis }),
  reply: giving({ status: word(['done', 'waiting_for_approval', 'suggested']), ...taken, approvalUrl: z.string().optional(), reviewUrl: z.string().optional(), ...answer }).meta(forms('status', { ...outcome, suggested: ['reviewUrl'] })),
})
