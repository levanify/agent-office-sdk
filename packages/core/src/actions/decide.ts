import { z } from 'zod'
import { forms, giving, personOnly, taking, word } from '../define/action.ts'
import { answer, basis, callId, id, outcome, taken } from '../define/fields.ts'

const decision = taking({
  item: id.describe('The item of the review, the same ID again for an approval or a whole review, or signature for a signed file'),
  choice: z.string().max(200).describe('One of the choices shown. An agent may also say cannot_tell. For a whole review, a person sends agent to hand it over, or person to take it back. For the signature of a file, a person sends end, and then the file can be changed'),
  why: z.string().max(1_000).optional().describe('Why an agent chooses this. The person reads it. Needed when the agent decides'),
})
export const decide = personOnly({
  role: 'viewer',
  does: 'Approve a request, or choose numbers in a review. An agent only suggests choices, until a person hands it that review',
  input: taking({ id, decisions: z.array(decision).min(1).max(500).describe('Every item once. All of them count, or none'), changeId: callId, ...basis }),
  reply: giving({ status: word(['done', 'waiting_for_approval', 'suggested']), ...taken, approvalUrl: z.string().optional(), reviewUrl: z.string().optional(), decided: z.int().optional().describe('How many of these places are decided now. The others wait for a person'), ...answer }).meta(forms('status', { ...outcome, suggested: ['reviewUrl', 'decided'] }, ['decided?'])),
})
