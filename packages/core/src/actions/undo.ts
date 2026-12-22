import { z } from 'zod'
import { forms, giving, taking, word, writes } from '../define/action.ts'
import { answer, basis, callId, id, outcome, taken, told, toldFields } from '../define/fields.ts'

export const undo = writes({
  role: 'commenter',
  does: 'Take back a change, or everything one request did',
  input: taking({
    of: z.array(id).min(1).max(100).describe('Our IDs of changes, or of one request, from a reply or the history'),
    changeId: callId,
    ...basis,
  }),
  reply: giving({
    status: word(['done', 'waiting_for_approval', 'needs_review']),
    ...taken,
    revision: z.int().optional().describe('Final saved revision when just one file was changed without folder changes'),
    approvalUrl: z.string().optional(),
    reviewUrl: z.string().optional(),
    ...told,
    ...answer,
  }).meta(
    forms('status', { ...outcome, done: [...outcome.done, 'revision?'], needs_review: ['reviewUrl'] }, toldFields),
  ),
})
