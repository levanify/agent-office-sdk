import { z } from 'zod'
import { forms, giving, taking, writes, word } from '../define/action.ts'
import { answer, basis, callId, id, version } from '../define/fields.ts'
import { presentation, presentationControl, presentationStates, screen } from '../define/presentation.ts'

const presented = presentation.screen
const sequence = z.int().positive()
const selection = z.string().min(1).max(500).describe('A cell or rectangle on a named sheet, such as Plan!B2:C4')
const selecting = { selection, baseRevision: version } as const
const participant = giving({ name: z.string(), selection: z.string().optional() })
const statuses = {
  active: ['screen'],
  waiting: ['screen', ...presentationStates.waiting],
  closed: ['screen'],
  rejected: ['screen'],
  selecting: ['revision', 'people', 'selection?'],
  left: ['revision'],
} as const
export const session = writes({
  role: 'editor',
  does: 'Inspect or control a live deck presentation explicitly shared by this user, or share a live spreadsheet selection',
  input: taking({
    id,
    changeId: callId,
    ...basis,
    command: z.discriminatedUnion('action', [
      taking({ action: z.literal('join'), ...selecting }),
      taking({ action: z.literal('observe'), session: id }),
      taking({ action: z.literal('select'), session: id, sequence, ...selecting }),
      taking({ action: z.literal('leave'), session: id, sequence }),
      taking({ action: z.literal('start'), allowControl: z.literal(true), screen }),
      taking({ action: z.literal('inspect') }),
      taking({ action: z.literal('send'), session: id, sequence, control: presentationControl }),
      taking({ action: z.literal('report'), session: id, sequence, screen, rejected: z.boolean().optional() }),
      taking({ action: z.literal('close'), session: id }),
    ]),
  }),
  reply: giving({
    id,
    ...presentation,
    ...answer,
    status: word(['active', 'waiting', 'closed', 'rejected', 'selecting', 'left']),
    screen: presented.optional(),
    revision: version.optional(),
    selection: z.string().optional(),
    people: z.array(participant).optional(),
  })
    .refine(
      (result) =>
        result.status === 'selecting' || result.status === 'left'
          ? result.screen === undefined &&
            result.pending === undefined &&
            result.revision !== undefined &&
            (result.status === 'left'
              ? result.people === undefined && result.selection === undefined
              : result.people !== undefined)
          : result.screen !== undefined &&
            result.revision === undefined &&
            result.people === undefined &&
            result.selection === undefined &&
            (result.status === 'waiting' ? result.pending !== undefined : result.pending === undefined),
      'Missing fields for this session status',
    )
    .meta(forms('status', statuses, ['id', 'session', 'sequence', 'expires'])),
})
