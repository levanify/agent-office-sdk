import { z } from 'zod'
import { forms, giving, taking, writes } from '../define/action.ts'
import { answer, basis, callId, id } from '../define/fields.ts'
import { presentation, presentationControl, presentationStates, showFields, screen } from '../define/presentation.ts'

const sequence = z.int().positive()
export const session = writes({
  role: 'editor',
  does: 'Inspect or control a live deck presentation explicitly shared by this user',
  input: taking({
    id, changeId: callId, ...basis,
    command: z.discriminatedUnion('action', [
      taking({ action: z.literal('start'), allowControl: z.literal(true), screen }),
      taking({ action: z.literal('inspect') }),
      taking({ action: z.literal('send'), session: id, sequence, control: presentationControl }),
      taking({ action: z.literal('report'), session: id, sequence, screen, rejected: z.boolean().optional() }),
      taking({ action: z.literal('close'), session: id }),
    ]),
  }),
  reply: giving({ id, ...presentation, ...answer }).meta(forms('status', presentationStates, ['id', ...showFields])),
})
