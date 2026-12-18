import { z } from 'zod'
import { forms, giving, taking, word, writes } from '../define/action.ts'
import { answer, basis, callId, id, taken } from '../define/fields.ts'

export const merge = writes({
  role: 'editor',
  does: 'Merge a draft, or list its conflicts',
  input: taking({ id, draft: id, baseRevision: z.int(), close: z.boolean().default(false), changeId: callId, ...basis }),
  reply: giving({ ...taken, status: word(['merged', 'needs_review', 'closed']), revision: z.int().optional(), reviewUrl: z.string().optional(), ...answer })
    .meta(forms('status', { merged: ['change', 'revision'], needs_review: ['reviewUrl'], closed: [] })),
})
