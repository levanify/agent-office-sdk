import type { Guard, Context, RawEdit, Refusal } from '@office/core'
import { deck } from '@office/deck'
import { doc } from '@office/doc'
import { sheet } from '@office/sheet'
import { ownerRange, policyGuard, calculated, contextOf } from '../../../sheet/src/changing/on-the-rich-workbook.ts'
import { everyEdit as sheetEdits, onOldResults } from '../../../sheet/src/changing/every-edit.data.ts'
import { everyEdit as deckEdits } from '../decks/edit-cases.ts'
import { filled, TryDeck } from '../decks/try-deck.ts'
import { editsOfExample, formGuard } from '../documents/edit-cases.ts'
import { contextFrom, sampleDocument } from '../documents/sample-document.ts'
import { trackedDocument } from '../documents/tracked-document.ts'

export interface Trial {
  readonly guard?: Guard
  readonly keptFromOffice?: { readonly refused: Refusal['refused']; readonly until: RawEdit }
  readonly start: number
  readonly before: readonly RawEdit[]
  readonly edit: RawEdit
  readonly context: Context
}
export interface Trials {
  readonly starts: readonly Uint8Array[]
  readonly all: readonly Trial[]
  readonly missing: readonly string[]
}
export const allOf = ({ before, edit }: Trial): readonly RawEdit[] => [...before, edit]
const trials = (
  starts: readonly Uint8Array[],
  all: readonly Trial[],
  edits: readonly { readonly name: string }[],
): Trials => {
  const tried = new Set(all.map((t) => t.edit.edit))
  return { starts, all, missing: edits.map((e) => e.name).filter((name) => !tried.has(name)) }
}

const onSheet = 'Revenue!Regions',
  columns = {
    edit: 'addChart',
    on: 'Revenue!J2',
    kind: 'column',
    name: 'Regions',
    title: 'Regions',
    data: { range: 'Revenue!A2:C4' },
  },
  steps = { edit: 'addChart', on: 'Revenue!J2', kind: 'bridge', name: 'Bridge', data: { range: 'Revenue!A7:B9' } }
const chartsOnSheets: readonly RawEdit[] = [
  { edit: 'setChartData', chart: onSheet, data: { range: 'Revenue!A2:B4' } },
  { edit: 'addSeries', chart: onSheet, data: { series: [{ name: '=Revenue!D2', values: 'Revenue!D3:D4' }] } },
  { edit: 'removeSeries', chart: onSheet, series: 'FY26' },
  { edit: 'moveSeries', chart: onSheet, series: 'FY26', to: 1 },
  { edit: 'setSeries', chart: onSheet, series: 'FY26', kind: 'line', colour: { theme: 'accent2' } },
  { edit: 'setAxis', chart: onSheet, axis: 'values', least: 0, most: 400, format: '#,##0' },
  { edit: 'setChartText', chart: onSheet, title: 'Said better', legend: 'bottom' },
  { edit: 'setChartStyle', chart: onSheet, gap: 60, colours: [{ theme: 'accent3' }] },
  { edit: 'copyChart', chart: onSheet, to: 'Deals!H2' },
  { edit: 'moveChartToSheet', chart: onSheet, name: 'Dashboard', position: 2 },
  { edit: 'deleteShapes', shapes: [onSheet] },
  { edit: 'placeOnSheet', shape: onSheet, at: 'Revenue!K12', width: 320, height: 200 },
]
export function trialsOfSheets(): Trials {
  const trial = (edit: RawEdit, ...before: readonly RawEdit[]): Trial => ({
    start: 0,
    before,
    edit,
    context: contextOf(),
  })
  const charts = [
    trial(columns),
    ...chartsOnSheets.map((edit) => trial(edit, columns)),
    trial({ edit: 'setFinanceParts', chart: 'Revenue!Bridge', totals: ['Operating cost'] }, steps),
  ]
  return trials(
    [calculated()],
    [
      ...sheetEdits.flatMap(({ edit, inputs }) => inputs.map((input) => trial({ edit, ...input }))),
      ...onOldResults.flatMap(({ edit, inputs, first }) => inputs.map((input) => trial({ edit, ...input }, first))),
      ...charts,
      {
        ...trial(ownerRange),
        guard: policyGuard(ownerRange.edit),
        keptFromOffice: { refused: 'unsupported', until: { ...ownerRange, grants: null } },
      },
    ],
    sheet.edits,
  )
}
export function trialsOfDecks(): Trials {
  const file = filled(),
    slides = file.save(),
    tried = new TryDeck(slides, { linked: { number: 48.2, shown: '48.2', mark: 'q/r_1|one' } }),
    [remark] = file.deck.margin.comments,
    comment = remark?.id ?? ''
  const trial = (edit: RawEdit, ...before: readonly RawEdit[]): Trial => ({
      start: 0,
      before,
      edit,
      context: tried.context(),
    }),
    link = { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: '12%' }, artifact: 'a_1', address: 'Model!C12' }
  return trials(
    [slides],
    [
      ...deckEdits.flatMap(({ edit, inputs }) => inputs.map((input) => trial({ edit, ...input }))),
      trial(
        { edit: 'setFinanceParts', chart: 'Slide 1/Bridge', totals: ['2025'] },
        {
          edit: 'addChart',
          on: 'Slide 1',
          kind: 'bridge',
          name: 'Bridge',
          data: { labels: ['2023', '2024', '2025'], series: [{ name: 'Step', values: [40, -12, 30] }] },
        },
      ),
      trial({ edit: 'updateLinks', links: 'all' }, link),
      trial({ edit: 'removeLink', at: 'Slide 1/Title 1' }, link),
      trial({ edit: 'replyToComment', comment, text: 'Yes' }),
      trial({ edit: 'editComment', comment, text: 'Really so?' }),
      trial({ edit: 'resolveComment', comment }),
      trial({ edit: 'deleteComment', comment }),
    ],
    deck.edits,
  )
}
export const trialsOfDocuments = (): Trials =>
  trials(
    [sampleDocument(), trackedDocument()],
    doc.edits.flatMap((e): readonly Trial[] => {
      const all = editsOfExample(e.name, e.example),
        last = all.at(-1),
        edit = last?.edit === 'setFinanceParts' ? { ...last, totals: ['2025'] } : last
      return edit === undefined
        ? []
        : [
            {
              start: e.name === 'reviewChanges' ? 1 : 0,
              before: all.slice(0, -1),
              edit,
              context: contextFrom('e'),
              ...(e.name === 'form' ? { guard: formGuard() } : {}),
            },
          ]
    }),
    doc.edits,
  )
