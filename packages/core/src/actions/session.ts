import { oneBy } from '../define/one-by.ts'
import { filterCommand, filterScreen } from '../define/filter-session.ts'
import { foldCommand, foldScreen } from '../define/fold-session.ts'
import { Schema } from 'effect'
import { forms, giving, taking, writes, word } from '../define/action.ts'
import { answer, basis, callId, id, version } from '../define/fields.ts'
import { presentation, presentationControl, presentationStates, screen } from '../define/presentation.ts'
import { pdfCommand, pdfScreen } from '../define/pdf-navigation.ts'

const sequence = Schema.Int.check(Schema.isGreaterThan(0))
const presentationCommand = oneBy('action', [
  taking({ action: Schema.Literal('start'), allowControl: Schema.Literal(true), screen }),
  taking({ action: Schema.Literal('inspect') }),
  taking({ action: Schema.Literal('send'), session: id, sequence, control: presentationControl }),
  taking({
    action: Schema.Literal('report'),
    session: id,
    sequence,
    screen,
    rejected: Schema.optional(Schema.Boolean),
  }),
  taking({ action: Schema.Literal('close'), session: id }),
])
const opened = { id, session: id, sequence, expires: Schema.String } as const
const privateStates = { active: ['screen'], closed: ['screen'] } as const
const privateForms = forms('status', privateStates, ['id', 'session', 'sequence', 'expires'])
const privateStatus = word(['active', 'closed'])
export const pdfSession = Object.freeze({
  does: 'Navigate a private PDF session with pdf.navigate',
  input: taking({ id, changeId: callId, ...basis, command: pdfCommand }),
  reply: giving({ ...opened, status: privateStatus, screen: pdfScreen, ...answer }).annotate(privateForms),
})
const selection = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(500)).annotate({
  description:
    'Cells on a named sheet, such as Plan!B2:C4, a paragraph or words in it, such as paragraph 3 "net debt", or a slide or a shape on it, such as Slide 2/Title 1',
})
const selecting = { selection, baseRevision: version } as const
export const mostPeopleListed = 500
const participant = giving({ name: Schema.String, selection: Schema.optional(Schema.String) })
const selected = {
  revision: Schema.optional(version),
  selection: Schema.optional(
    Schema.String.annotate({ description: 'Where the selection is now. Other changes can move or remove it' }),
  ),
  people: Schema.optional(Schema.Array(participant).check(Schema.isMaxLength(mostPeopleListed))),
  others: Schema.optional(
    Schema.Int.check(Schema.isGreaterThan(0)).annotate({
      description: 'How many more people are here than people lists',
    }),
  ),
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
const selectionCommand = oneBy('action', [
  taking({ action: Schema.Literal('join'), ...selecting }),
  taking({ action: Schema.Literal('observe'), session: id }),
  taking({ action: Schema.Literal('select'), session: id, sequence, ...selecting }),
  taking({ action: Schema.Literal('leave'), session: id, sequence }),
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
  input: taking({ id, changeId: callId, ...basis, command: Schema.Union([presentationCommand, selectionCommand]) }),
  reply: giving({
    id,
    ...presentation,
    ...answer,
    status: word(['active', 'waiting', 'closed', 'rejected', 'selecting', 'left']),
    screen: Schema.optional(presented),
    ...selected,
  })
    .check(Schema.makeFilter(fits, { message: unfit }))
    .annotate(forms('status', statuses, sessionFields)),
})
export const session = writes({
  role: 'editor',
  does: 'Control a shared deck presentation, navigate a PDF with pdf.navigate or fold headings in a private document.collapse session, share a live spreadsheet, document or slide selection or save private views with spreadsheet.filterView',
  input: taking({
    id,
    changeId: callId,
    ...basis,
    command: Schema.Union([presentationCommand, pdfCommand, foldCommand, selectionCommand, filterCommand]),
  }),
  reply: giving({
    id,
    ...presentation,
    ...answer,
    status: word(['active', 'waiting', 'closed', 'rejected', 'selecting', 'left']),
    screen: Schema.optional(Schema.Union([presented, pdfScreen, foldScreen, filterScreen])),
    ...selected,
  })
    .check(Schema.makeFilter(fits, { message: unfit }))
    .annotate(forms('status', statuses, sessionFields)),
})

const spreadsheetStates = { active: ['screen'], ...selectionStates } as const
const spreadsheetSession = Object.freeze({
  does: 'Share a live spreadsheet selection or save private views with spreadsheet.filterView',
  input: taking({ id, changeId: callId, ...basis, command: Schema.Union([selectionCommand, filterCommand]) }),
  reply: giving({
    ...opened,
    status: word(['active', 'selecting', 'left']),
    screen: Schema.optional(filterScreen),
    ...selected,
    ...answer,
  })
    .check(Schema.makeFilter(fits, { message: unfit }))
    .annotate(forms('status', spreadsheetStates, sessionFields)),
})
const documentStates = { ...privateStates, ...selectionStates } as const
const documentSession = Object.freeze({
  does: 'Share a live document selection or fold headings in a private view with document.collapse',
  input: taking({ id, changeId: callId, ...basis, command: Schema.Union([foldCommand, selectionCommand]) }),
  reply: giving({
    ...opened,
    status: word(['active', 'closed', 'selecting', 'left']),
    screen: Schema.optional(foldScreen),
    ...selected,
    ...answer,
  })
    .check(Schema.makeFilter(fits, { message: unfit }))
    .annotate(forms('status', documentStates, sessionFields)),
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
] as const
export function sessionFor(installed: Pick<ReadonlySet<string>, 'has'>) {
  const available = providers.filter(({ name }) => installed.has(name))
  if (available.length === providers.length) return session
  const [first] = available
  if (first === undefined)
    return {
      does: 'No session provider is installed',
      input: taking({ id, changeId: callId, ...basis, command: Schema.Never }),
      reply: Schema.Never,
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
      command: Schema.Union([...new Set(available.flatMap(({ commands }) => [...commands]))]),
    }),
    reply: giving({
      ...opened,
      status: word(['active', ...others]),
      screen: Schema.optional(Schema.Union(available.map((p) => p.screen))),
      ...available.reduce<Schema.Struct.Fields>((all, { also }) => ({ ...all, ...also }), {}),
      ...answer,
    })
      .check(Schema.makeFilter(fits, { message: unfit }))
      .annotate(forms('status', states, sessionFields)),
  }
}
