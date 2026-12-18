import { z } from 'zod'
import { forms, giving, taking, writes } from '../define/action.ts'
import { answer, based, callId, cell, dependents, id, next, rawEdit, status, taken, version } from '../define/fields.ts'

export const edit = writes({
  role: 'commenter',
  does: 'Apply edits together, or none of them',
  input: taking({
    id, draft: z.string().max(200).optional().describe('"new" starts a private copy, and its ID goes on with it'), baseRevision: version,
    reliedOn: z.array(z.string().max(500)).min(1).max(1_000).optional().describe('Leave it out, and the edit relies on everything you were shown. Or name the "seen" of single replies, if it depends only on what those showed'),
    edits: z.array(rawEdit).min(1).max(1_000), changeId: callId, ...based,
  }),
  reply: giving({
    status, approvalUrl: z.string().optional(), ...taken, revision: z.int().optional(), draft: id.optional(), moved: z.int().optional().describe('How many calculated results of a spreadsheet are different now, also those that are not listed'),
    changes: z.array(giving({ place: z.string(), was: z.string().optional().describe('What stood there before'), now: cell.optional(), text: z.string().optional(), wrote: z.boolean().optional().describe('This edit wrote it. Without it, the place changed because of the edit') }))
      .describe('What you had read and moved comes first, the largest move first. What the edit itself wrote comes last, and is short'),
    alsoChanged: z.array(giving({ id, place: z.string() })).describe('What somebody else changed since you read it for this request. The edit was made all the same, as "reliedOn" left it out'), dependents,
    errors: z.array(giving({ place: z.string(), error: z.string() })), made: z.array(giving({ as: z.string(), id: z.string(), place: z.string() })).optional(),
    notes: z.array(z.string()).optional(), next, ...answer,
  }).meta(forms('status', { done: ['change', 'revision'], waiting_for_approval: ['approvalUrl'] }, ['draft?', 'moved?', 'dependents?', 'made?', 'notes?', 'next?'])),
})
