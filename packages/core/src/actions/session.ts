import { foldCommand, foldScreen } from '../define/fold-session.ts'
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
const privateOutline = Object.freeze({
  does: 'Fold headings in a private view with document.collapse',
  input: taking({ id, changeId: callId, ...basis, command: foldCommand }),
  reply: giving({
    id,
    session: id,
    sequence,
    expires: z.string(),
    status: z.enum(['active', 'closed']),
    screen: foldScreen,
    ...answer,
  }),
})
export const session = writes({
  role: 'editor',
  does: 'Control a shared deck presentation, navigate a PDF with pdf.navigate or fold headings in a private document.collapse session',
  input: taking({ id, changeId: callId, ...basis, command: z.union([presentationCommand, pdfCommand, foldCommand]) }),
  reply: giving({ id, ...presentation, ...answer, screen: z.union([presentation.screen, pdfScreen, foldScreen]) }).meta(
    states,
  ),
})
export function sessionFor(installed: Pick<ReadonlySet<string>, 'has'>) {
  const deck = installed.has('deck'),
    pdf = installed.has('pdf'),
    doc = installed.has('document')
  if (deck && pdf && doc) return session
  if (!doc && !(deck && pdf)) return pdf ? pdfSession : deckSession
  if (!deck && !pdf) return privateOutline
  if (!deck)
    return {
      does: pdfSession.does + ' or ' + privateOutline.does,
      input: pdfSession.input.extend({ command: z.union([pdfCommand, foldCommand]) }),
      reply: pdfSession.reply.extend({ screen: z.union([pdfScreen, foldScreen]) }),
    }
  return {
    does: deckSession.does + ' or ' + (doc ? privateOutline.does : pdfSession.does),
    input: deckSession.input.extend({ command: z.union([presentationCommand, doc ? foldCommand : pdfCommand]) }),
    reply: deckSession.reply
      .extend({ screen: z.union([presentation.screen, doc ? foldScreen : pdfScreen]) })
      .meta(states),
  }
}
