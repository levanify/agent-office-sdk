import { z } from 'zod'
import { forms, giving, taking, word, writes } from '../define/action.ts'
import { answer, basis, callId, id, kinds, taken, type } from '../define/fields.ts'

export const create = writes({
  role: 'editor',
  does: 'Make a spreadsheet, deck, document or folder',
  input: taking({
    type: z.enum(kinds), title: z.string().min(1).max(255), in: z.string().max(2_000).optional().describe('A workspace or folder, by ID or by path'),
    from: z.string().max(200).optional().describe('An upload, or a file to copy'), changeId: callId, ...basis,
  }),
  reply: giving({
    status: word(['done', 'waiting_for_approval']).describe('A person has to say yes first if the copy would show someone content that they cannot open today'),
    approvalUrl: z.string().optional(), ...taken, id: id.optional(), type, revision: z.int().optional(), in: id, url: z.string().optional(), existed: z.boolean(),
    notes: z.array(z.string()).max(100).optional().describe('What we could not read exactly, or left out'), ...answer,
  }).meta(forms('status', { done: ['change', 'id', 'revision', 'url'], waiting_for_approval: ['approvalUrl'] })),
})
