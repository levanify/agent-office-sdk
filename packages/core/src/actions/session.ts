import { foldCommand, foldScreen } from '../define/fold-session.ts'
import { z } from 'zod'
import { forms, giving, taking, writes, word } from '../define/action.ts'
import { answer, basis, callId, id, version } from '../define/fields.ts'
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
const selectionCommand = z.discriminatedUnion('action', [
  taking({ action: z.literal('join'), ...selecting }),
  taking({ action: z.literal('observe'), session: id }),
  taking({ action: z.literal('select'), session: id, sequence, ...selecting }),
  taking({ action: z.literal('leave'), session: id, sequence }),
])
export const session = writes({
  role: 'editor',
  does: 'Control a shared deck presentation, navigate a PDF with pdf.navigate or fold headings in a private document.collapse session, or share a live spreadsheet selection',
  input: taking({
    id,
    changeId: callId,
    ...basis,
    command: z.union([presentationCommand, pdfCommand, foldCommand, selectionCommand]),
  }),
  reply: giving({
    id,
    ...presentation,
    ...answer,
    status: word(['active', 'waiting', 'closed', 'rejected', 'selecting', 'left']),
    screen: z.union([presentation.screen, pdfScreen, foldScreen]).optional(),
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
export function sessionFor(installed: Pick<ReadonlySet<string>, 'has'>) {
  const deck = installed.has('deck'),
    pdf = installed.has('pdf'),
    doc = installed.has('document')
  if (deck && pdf && doc && installed.has('spreadsheet')) return session
  if (deck && pdf && doc)
    return {
      does: [deckSession.does, pdfSession.does, privateOutline.does].join(' or '),
      input: deckSession.input.extend({ command: z.union([presentationCommand, pdfCommand, foldCommand]) }),
      reply: deckSession.reply.extend({ screen: z.union([presentation.screen, pdfScreen, foldScreen]) }).meta(states),
    }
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
