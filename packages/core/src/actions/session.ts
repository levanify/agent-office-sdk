import { filterCommand, filterScreen } from '../define/filter-session.ts'
import { boardCommand, boardView } from '../define/board-session.ts'
import { coeditCommand, coeditScreen } from '../define/coedit-session.ts'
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
  does: 'Inspect or control a live deck presentation explicitly shared by this user, or share a live slide selection with deck.coedit',
  input: taking({ id, changeId: callId, ...basis, command: z.union([presentationCommand, coeditCommand]) }),
  reply: z.union([
    giving({ id, ...presentation, ...answer }).meta(states),
    giving({
      id,
      session: id,
      sequence,
      expires: z.string(),
      status: z.enum(['active', 'closed']),
      screen: coeditScreen,
      ...answer,
    }),
  ]),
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
const selectionStates = {
  selecting: ['revision', 'people', 'selection?'],
  left: ['revision'],
} as const
const sessionFields = ['id', 'session', 'sequence', 'expires'] as const
const statuses = {
  active: ['screen'],
  waiting: ['screen', ...presentationStates.waiting],
  closed: ['screen'],
  rejected: ['screen'],
  ...selectionStates,
} as const
const selectionCommand = z.discriminatedUnion('action', [
  taking({ action: z.literal('join'), ...selecting }),
  taking({ action: z.literal('observe'), session: id }),
  taking({ action: z.literal('select'), session: id, sequence, ...selecting }),
  taking({ action: z.literal('leave'), session: id, sequence }),
])
export const session = writes({
  role: 'editor',
  does: 'Control a shared deck presentation, navigate a PDF with pdf.navigate or fold headings in a private document.collapse session, share a live spreadsheet selection, share a slide selection with deck.coedit or save private views with spreadsheet.filterView, prepare notes with board.brainstorm or join rooms with board.breakout',
  input: taking({
    id,
    changeId: callId,
    ...basis,
    command: z.union([
      presentationCommand,
      coeditCommand,
      pdfCommand,
      foldCommand,
      selectionCommand,
      boardCommand,
      filterCommand,
    ]),
  }),
  reply: giving({
    id,
    ...presentation,
    ...answer,
    status: word(['active', 'waiting', 'closed', 'rejected', 'selecting', 'left']),
    screen: z.union([presentation.screen, coeditScreen, pdfScreen, foldScreen, boardView, filterScreen]).optional(),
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
    .meta(forms('status', statuses, sessionFields)),
})

const selectionReply = giving({
  id,
  session: id,
  sequence,
  expires: z.string(),
  status: z.enum(['selecting', 'left']),
  revision: version,
  selection: z.string().optional(),
  people: z.array(participant).optional(),
  ...answer,
})
  .refine(
    (result) =>
      result.status === 'left'
        ? result.people === undefined && result.selection === undefined
        : result.people !== undefined,
    'Missing fields for this session status',
  )
  .meta(forms('status', selectionStates, sessionFields))
const spreadsheetSession = Object.freeze({
  does: 'Share a live spreadsheet selection or save private views with spreadsheet.filterView',
  input: taking({ id, changeId: callId, ...basis, command: z.union([selectionCommand, filterCommand]) }),
  reply: z.union([
    selectionReply,
    giving({
      id,
      session: id,
      sequence,
      expires: z.string(),
      status: z.literal('active'),
      screen: filterScreen,
      ...answer,
    }),
  ]),
})
const privateBoard = Object.freeze({
  does: 'Prepare private notes with board.brainstorm and explicitly reveal them with edit and boardReveal or manage rooms with board.breakout',
  input: taking({ id, changeId: callId, ...basis, command: boardCommand }),
  reply: giving({
    id,
    session: id,
    sequence,
    expires: z.string(),
    status: z.enum(['active', 'closed']),
    screen: boardView,
    ...answer,
  }),
})
const providers = [
  ['deck', deckSession],
  ['pdf', pdfSession],
  ['document', privateOutline],
  ['spreadsheet', spreadsheetSession],
  ['board', privateBoard],
] as const
export function sessionFor(installed: Pick<ReadonlySet<string>, 'has'>) {
  const available = providers.filter(([name]) => installed.has(name)).map(([, provider]) => provider)
  if (available.length === providers.length) return session
  const [first] = available
  if (first === undefined)
    return {
      does: 'No session provider is installed',
      input: taking({ id, changeId: callId, ...basis, command: z.never() }),
      reply: z.never(),
    }
  if (available.length === 1) return first
  return {
    does: available.map((provider) => provider.does).join(' or '),
    input: taking({
      id,
      changeId: callId,
      ...basis,
      command: z.union(available.map((provider) => provider.input.shape.command)),
    }),
    reply: z.union(available.map((provider) => provider.reply)),
  }
}
