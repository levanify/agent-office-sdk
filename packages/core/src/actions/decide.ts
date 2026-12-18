import { z } from 'zod'
import { personOnly, taking } from '../define/action.ts'
import { answered, basis, callId, id } from '../define/fields.ts'

export const decide = personOnly({
  role: 'viewer',
  does: 'Approve a request, or choose a number in a review',
  input: taking({ id, item: id, choice: z.string(), changeId: callId, ...basis }),
  reply: answered,
})
