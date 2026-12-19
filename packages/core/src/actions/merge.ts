import { z } from 'zod'
import { forms, giving, taking, word, writes } from '../define/action.ts'
import { answer, basis, callId, id, taken, version, told, toldFields } from '../define/fields.ts'

export const merge = writes({
  role: 'editor',
  does: 'Merge a draft, or list its conflicts',
  input: taking({ id, draft: id, review: id.optional().describe('Revision set from fetch draft. Refuse if a reviewed version changed'), baseRevision: version, close: z.boolean().default(false), changeId: callId, ...basis }),
  reply: giving({ ...taken, status: word(['merged', 'needs_review', 'closed', 'waiting_for_approval']), approvalUrl: z.string().optional(), revision: z.int().optional(), reviewUrl: z.string().optional(), ...told, ...answer })
    .meta(forms('status', { merged: ['change', 'revision'], needs_review: ['reviewUrl'], closed: ['change?', 'revision?'], waiting_for_approval: ['approvalUrl'] }, toldFields)),
})
