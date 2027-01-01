import { PersonId, type Guard, type RawEdit } from '@office/core'
import { Schema } from 'effect'

const Fields = Schema.Record(Schema.String, Schema.Unknown)
const comment = { edit: 'addComment', at: 'Summary, paragraph 1 "18.4%"', text: 'Is this before tax?' } as const,
  source = { edit: 'citeSource', at: 'Summary', web: 'https://example.com/report' } as const
const ours: ReadonlyMap<string, readonly RawEdit[]> = new Map<string, readonly RawEdit[]>([
  [
    'populate',
    [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Dear {{client}}' }] },
      { edit: 'populate', values: { client: 'Ada' } },
    ],
  ],
  ['removeLink', [{ edit: 'removeLink', at: 'Outlook, paragraph 1' }]],
  ['joinParagraphs', [{ edit: 'joinParagraphs', first: 'Results, paragraph 2' }]],
  ['addComment', [comment]],
  ['citeSource', [source]],
  ['removeSource', [source, { edit: 'removeSource', at: 'Summary' }]],
  ['replyToComment', [comment, { edit: 'replyToComment', comment: 'm_e00001', text: 'Yes' }]],
  ['editComment', [comment, { edit: 'editComment', comment: 'm_e00001', text: 'Is this after tax?' }]],
  ['resolveComment', [comment, { edit: 'resolveComment', comment: 'm_e00001' }]],
  ['deleteComment', [comment, { edit: 'deleteComment', comment: 'm_e00001' }]],
])
const onCharts: ReadonlySet<string> = new Set([
  'setChartData',
  'addSeries',
  'removeSeries',
  'moveSeries',
  'setSeries',
  'setAxis',
  'setFinanceParts',
  'setChartText',
  'setChartStyle',
  'copyChart',
])
export function formGuard(): Guard {
  const person = Schema.decodeUnknownSync(PersonId)('u_1')
  return { principal: { role: 'owner', via: 'person', person, member: (id) => id === person } }
}
function beforeEdit(name: string): readonly RawEdit[] {
  if (name === 'form')
    return [
      {
        edit: 'control',
        at: 'paragraph 1',
        options: [
          { value: 'new', label: 'New' },
          { value: 'ok', label: 'Approved' },
        ],
        selected: 'new',
      },
    ]
  const series =
    name === 'setFinanceParts'
      ? [{ name: 'Step', values: [40, -12, 30] }]
      : [
          { name: 'Revenue', values: [100, 112, 131] },
          { name: 'Margin', values: [0.1, 0.2, -0.3] },
        ]
  return onCharts.has(name)
    ? [
        {
          edit: 'addChart',
          where: { after: 'Summary' },
          kind: name === 'setFinanceParts' ? 'bridge' : 'column',
          data: { labels: ['2023', '2024', '2025'], series },
        },
      ]
    : []
}
export const editsOfExample = (name: string, example: unknown): readonly RawEdit[] =>
  ours.get(name) ?? [...beforeEdit(name), { ...Schema.decodeUnknownSync(Fields)(example), edit: name }]
