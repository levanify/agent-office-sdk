import { z } from 'zod'
import { forms, giving, taking, writes } from '../define/action.ts'
import { answer, basis, callId, id } from '../define/fields.ts'
import { presentation, presentationControl, presentationStates, showFields, screen } from '../define/presentation.ts'
import { pdfCommand, pdfScreen } from '../define/pdf-navigation.ts'

const sequence = z.int().positive()
const presentationCommand = z.discriminatedUnion('action', [
  taking({ action: z.literal('start'), allowControl: z.literal(true), screen }),
  taking({ action: z.literal('inspect') }),
  taking({ action: z.literal('send'), session: id, sequence, control: presentationControl }),
  taking({ action: z.literal('report'), session: id, sequence, screen, rejected: z.boolean().optional() }),
  taking({ action: z.literal('close'), session: id }),
])
const states = forms('status', presentationStates, ['id', ...showFields])
export const deckSession = Object.freeze({
  does: 'Inspect or control a live deck presentation explicitly shared by this user',
  input: taking({ id, changeId: callId, ...basis, command: presentationCommand }),
  reply: giving({ id, ...presentation, ...answer }).meta(states),
})
export const pdfSession = Object.freeze({
  does: 'Navigate a private PDF session with pdf.navigate',
  input: taking({ id, changeId: callId, ...basis, command: pdfCommand }),
  reply: giving({
    id,
    session: id,
    sequence,
    expires: z.string(),
    status: z.enum(['active', 'closed']),
    screen: pdfScreen,
    ...answer,
  }),
})
export const session = writes({
  role: 'editor',
  does: 'Control a deck presentation shared by its presenter or navigate a private PDF session with pdf.navigate',
  input: taking({ id, changeId: callId, ...basis, command: z.union([presentationCommand, pdfCommand]) }),
  reply: giving({ id, ...presentation, ...answer, screen: z.union([presentation.screen, pdfScreen]) }).meta(states),
})
