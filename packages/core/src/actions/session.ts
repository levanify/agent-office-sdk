import { filterCommand, filterScreen } from '../define/filter-session.ts'
import { boardCommand, boardView } from '../define/board-session.ts'
import { foldCommand, foldScreen } from '../define/fold-session.ts'
import { z } from 'zod'
import { forms, giving, taking, writes, word } from '../define/action.ts'
import { answer, basis, callId, id, version } from '../define/fields.ts'
import { presentation, presentationControl, presentationStates, screen } from '../define/presentation.ts'
import { pdfCommand, pdfScreen } from '../define/pdf-navigation.ts'

const sequence = z.int().positive()
const presentationCommand = z.discriminatedUnion('action', [
  taking({ action: z.literal('start'), allowControl: z.literal(true), screen }),
  taking({ action: z.literal('inspect') }),
  taking({ action: z.literal('send'), session: id, sequence, control: presentationControl }),
  taking({ action: z.literal('report'), session: id, sequence, screen, rejected: z.boolean().optional() }),
  taking({ action: z.literal('close'), session: id }),
])
const opened = { id, session: id, sequence, expires: z.string() } as const
const privateStates = { active: ['screen'], closed: ['screen'] } as const
const privateForms = forms('status', privateStates, ['id', 'session', 'sequence', 'expires'])
const privateStatus = word(['active', 'closed'])
export const pdfSession = Object.freeze({
  does: 'Navigate a private PDF session with pdf.navigate',
  input: taking({ id, changeId: callId, ...basis, command: pdfCommand }),
  reply: giving({ ...opened, status: privateStatus, screen: pdfScreen, ...answer }).meta(privateForms),
})
const selection = z
  .string()
  .min(1)
  .max(500)
  .describe(
    'Cells on a named sheet, such as Plan!B2:C4, a paragraph or words in it, such as paragraph 3 "net debt", or a slide or a shape on it, such as Slide 2/Title 1',
  )
const selecting = { selection, baseRevision: version } as const
export const mostPeopleListed = 500
const participant = giving({ name: z.string(), selection: z.string().optional() })
const selected = {
  revision: version.optional(),
  selection: z.string().optional().describe('Where the selection is now. Other changes can move or remove it'),
  people: z.array(participant).max(mostPeopleListed).optional(),
  others: z.int().positive().optional().describe('How many more people are here than people lists'),
} as const
const selectionStates = {
  selecting: ['revision', 'people', 'selection?', 'others?'],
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
const unfit = 'Missing fields for this session status'
const fits = (reply: Readonly<Record<string, unknown>>): boolean => {
  const has = (field: string): boolean => reply[field] !== undefined
  if (reply['status'] === 'selecting') return has('revision') && has('people') && !has('screen') && !has('pending')
  if (reply['status'] === 'left')
    return has('revision') && !['people', 'others', 'selection', 'screen', 'pending'].some(has)
  return (
    has('screen') &&
    !['revision', 'people', 'others', 'selection'].some(has) &&
    has('pending') === (reply['status'] === 'waiting')
  )
}
const presented = presentation.screen
export const deckSession = Object.freeze({
  does: 'Inspect or control a live deck presentation explicitly shared by this user, or share a live slide selection',
  input: taking({ id, changeId: callId, ...basis, command: z.union([presentationCommand, selectionCommand]) }),
  reply: giving({
    id,
    ...presentation,
    ...answer,
    status: word(['active', 'waiting', 'closed', 'rejected', 'selecting', 'left']),
    screen: presented.optional(),
    ...selected,
  })
    .refine(fits, unfit)
    .meta(forms('status', statuses, sessionFields)),
})
export const session = writes({
  role: 'editor',
  does: 'Control a shared deck presentation, navigate a PDF with pdf.navigate or fold headings in a private document.collapse session, share a live spreadsheet, document or slide selection or save private views with spreadsheet.filterView, prepare notes with board.brainstorm or join rooms with board.breakout',
  input: taking({
    id,
    changeId: callId,
    ...basis,
    command: z.union([presentationCommand, pdfCommand, foldCommand, selectionCommand, boardCommand, filterCommand]),
  }),
  reply: giving({
    id,
    ...presentation,
    ...answer,
    status: word(['active', 'waiting', 'closed', 'rejected', 'selecting', 'left']),
    screen: z.union([presented, pdfScreen, foldScreen, boardView, filterScreen]).optional(),
    ...selected,
  })
    .refine(fits, unfit)
    .meta(forms('status', statuses, sessionFields)),
})

const spreadsheetStates = { active: ['screen'], ...selectionStates } as const
const spreadsheetSession = Object.freeze({
  does: 'Share a live spreadsheet selection or save private views with spreadsheet.filterView',
  input: taking({ id, changeId: callId, ...basis, command: z.union([selectionCommand, filterCommand]) }),
  reply: giving({
    ...opened,
    status: word(['active', 'selecting', 'left']),
    screen: filterScreen.optional(),
    ...selected,
    ...answer,
  })
    .refine(fits, unfit)
    .meta(forms('status', spreadsheetStates, sessionFields)),
})
const documentStates = { ...privateStates, ...selectionStates } as const
const documentSession = Object.freeze({
  does: 'Share a live document selection or fold headings in a private view with document.collapse',
  input: taking({ id, changeId: callId, ...basis, command: z.union([foldCommand, selectionCommand]) }),
  reply: giving({
    ...opened,
    status: word(['active', 'closed', 'selecting', 'left']),
    screen: foldScreen.optional(),
    ...selected,
    ...answer,
  })
    .refine(fits, unfit)
    .meta(forms('status', documentStates, sessionFields)),
})
const privateBoard = Object.freeze({
  does: 'Prepare private notes with board.brainstorm and explicitly reveal them with edit and boardReveal or manage rooms with board.breakout',
  input: taking({ id, changeId: callId, ...basis, command: boardCommand }),
  reply: giving({ ...opened, status: privateStatus, screen: boardView, ...answer }).meta(privateForms),
})
const providers = [
  {
    name: 'deck',
    offer: deckSession,
    commands: [presentationCommand, selectionCommand],
    screen: presented,
    states: statuses,
    also: { pending: presentation.pending, ...selected },
  },
  { name: 'pdf', offer: pdfSession, commands: [pdfCommand], screen: pdfScreen, states: privateStates, also: {} },
  {
    name: 'document',
    offer: documentSession,
    commands: [foldCommand, selectionCommand],
    screen: foldScreen,
    states: documentStates,
    also: selected,
  },
  {
    name: 'spreadsheet',
    offer: spreadsheetSession,
    commands: [selectionCommand, filterCommand],
    screen: filterScreen,
    states: spreadsheetStates,
    also: selected,
  },
  { name: 'board', offer: privateBoard, commands: [boardCommand], screen: boardView, states: privateStates, also: {} },
] as const
export function sessionFor(installed: Pick<ReadonlySet<string>, 'has'>) {
  const available = providers.filter(({ name }) => installed.has(name))
  if (available.length === providers.length) return session
  const [first] = available
  if (first === undefined)
    return {
      does: 'No session provider is installed',
      input: taking({ id, changeId: callId, ...basis, command: z.never() }),
      reply: z.never(),
    }
  if (available.length === 1) return first.offer
  const states = available.reduce<Readonly<Record<string, readonly string[]>>>(
      (all, p) => ({ ...all, ...p.states }),
      {},
    ),
    others = Object.keys(states).filter((status) => status !== 'active')
  return {
    does: available.map(({ offer }) => offer.does).join(' or '),
    input: taking({
      id,
      changeId: callId,
      ...basis,
      command: z.union([...new Set(available.flatMap(({ commands }) => [...commands]))]),
    }),
    reply: giving({
      ...opened,
      status: word(['active', ...others]),
      screen: z.union(available.map((p) => p.screen)).optional(),
      ...available.reduce<z.core.$ZodLooseShape>((all, { also }) => ({ ...all, ...also }), {}),
      ...answer,
    })
      .refine(fits, unfit)
      .meta(forms('status', states, sessionFields)),
  }
}
