import { z } from 'zod'
import { forms, giving, word } from './action.ts'
import { answer, id, taken, type } from './fields.ts'

export const createReply = giving({
  status: word(['done', 'waiting_for_approval']).describe(
    'A person has to say yes first if the copy would show someone content that they cannot open today',
  ),
  approvalUrl: z.string().optional(),
  ...taken,
  id: id.optional(),
  type,
  revision: z.int().optional(),
  in: id,
  url: z.string().optional(),
  existed: z.boolean(),
  draft: id
    .optional()
    .describe('What was changed in the other program, as a draft. Nothing is in the file until you merge it'),
  reviewUrl: z.string().optional(),
  notes: z.array(z.string()).max(100).optional().describe('What we could not read exactly, or left out'),
  ...answer,
}).meta(
  forms('status', { done: ['change', 'id', 'revision', 'url'], waiting_for_approval: ['approvalUrl'] }, [
    'draft?',
    'reviewUrl?',
    'notes?',
  ]),
)
