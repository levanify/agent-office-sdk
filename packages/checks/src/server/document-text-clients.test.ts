import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { connections, travel, type Journey, type Look } from './document-journey.ts'
import { withInstalledClient } from './installed-client.ts'

const written = (...paragraphs: readonly string[]) => ({
  edit: 'insertBlocks',
  where: 'end',
  blocks: paragraphs.map((paragraph) => ({ paragraph })),
})
const styled = (find: string, style: Readonly<Record<string, unknown>>) => ({
  edit: 'setTextStyle',
  at: 'paragraph 1',
  part: { find },
  style,
})
const Runs = Schema.Array(giving({ from: Schema.Finite, to: Schema.Finite }))
const Words = giving({ text: Schema.String, runs: Runs })
const looks =
  (...names: readonly string[]): Journey['look'] =>
  async (at) => {
    const { text, runs } = Schema.decodeUnknownSync(Words)(await at('paragraph 1'))
    return runs.map((run) => [text.slice(run.from, run.to), ...names.map((name) => run[name] ?? null)])
  }
const words = async (at: Look) => (await at('paragraph 1'))['text']
const Correction = Schema.Struct({ original: Schema.String, replacement: Schema.String })
const corrections = async (at: Look, place: string) => {
  const { id, text } = Schema.decodeUnknownSync(Schema.Struct({ id: Schema.String, text: Schema.String }))(
    await at(`Proofing en-GB of ${place}`),
  )
  return { id, ...Schema.decodeUnknownSync(Correction)(JSON.parse(text)) }
}
const fonts = { font: 'Liberation Serif', size: 14, bold: true, italic: false, colour: '#325784' }
const plain = ['Liberation Sans', 11, false, false, null]
const journeys: readonly Journey[] = [
  {
    id: 'DO-01',
    given: [
      written('Net sales rose'),
      { edit: 'setTextStyle', at: 'paragraph 1', style: { font: 'Liberation Sans', size: 11 } },
    ],
    look: looks('font', 'size', 'bold', 'italic', 'colour'),
    before: [['Net sales rose', ...plain]],
    edits: [styled('sales', fonts), styled('s ', { italic: true })],
    after: [
      ['Net ', ...plain],
      ['sale', 'Liberation Serif', 14, true, false, '#325784'],
      ['s', 'Liberation Serif', 14, true, true, '#325784'],
      [' ', 'Liberation Sans', 11, false, true, null],
      ['rose', ...plain],
    ],
    invalid: [styled('Net', { size: 0 }), styled('Absent', { bold: true })],
  },
  {
    id: 'DO-02',
    given: [written('H2O and m2 old')],
    look: looks('raised', 'strike', 'highlight'),
    before: [['H2O and m2 old', null, null, null]],
    edits: [
      { ...styled('2', { raised: 'sub' }), part: { find: '2', which: 1 } },
      { ...styled('2', { raised: 'super', highlight: '#FFFF00' }), part: { find: '2', which: 2 } },
      styled('old', { strike: true, highlight: '#FFFF00' }),
    ],
    after: [
      ['H', null, null, null],
      ['2', 'sub', null, null],
      ['O and m', null, null, null],
      ['2', 'super', null, '#FFFF00'],
      [' ', null, null, null],
      ['old', null, true, '#FFFF00'],
    ],
    invalid: [styled('old', { raised: 'middle' })],
  },
  {
    id: 'DO-06',
    given: [written('Net sales and net sales', 'Net sales'), styled('Net sales', { bold: true })],
    look: async (at, file) => [await looks('bold')(at, file), (await at('paragraph 2'))['text']],
    before: [
      [
        ['Net sales', true],
        [' and net sales', false],
      ],
      'Net sales',
    ],
    edits: [{ edit: 'replaceText', find: 'Net sales', replacement: 'Revenue', in: ['paragraph 1'] }],
    after: [
      [
        ['Revenue', true],
        [' and net sales', false],
      ],
      'Net sales',
    ],
    invalid: [{ edit: 'replaceText', find: 'Net sales', replacement: 'Two\nlines' }],
  },
  {
    id: 'DO-07',
    given: [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Scope', named: 'Heading 1' }] },
      written('Café, 東京 and 👩‍👩‍👧.'),
    ],
    look: async (at) => (await at('Word count of paragraph 2'))['wordCount'],
    before: { words: 3, characters: 15, withoutSpaces: 12 },
    edits: [{ edit: 'setText', at: 'paragraph 2', part: { find: 'and' }, text: 'and also' }],
    after: { words: 4, characters: 20, withoutSpaces: 16 },
    invalid: [],
  },
  {
    id: 'DO-08',
    given: [written('Teh Adn plan', 'I recieve it'), styled('Adn', { language: 'x-none' })],
    look: words,
    before: 'Teh Adn plan',
    edits: async (at) => {
      const { id, replacement } = await corrections(at, 'paragraph 1')
      return [{ edit: 'setText', at: id, text: replacement }]
    },
    after: 'The Adn plan',
    invalid: [{ edit: 'setText', at: 'paragraph 9', text: 'Absent' }],
  },
  {
    id: 'DO-11',
    given: [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: ['Scope', 'Method'].map((paragraph) => ({ paragraph, named: 'Heading 1' })),
      },
      { edit: 'setNamedStyle', name: 'Heading 1', text: { size: 16, bold: true, colour: '#111111' } },
      { edit: 'setTextStyle', at: 'paragraph 2', style: { size: 20 } },
    ],
    look: async (at) => {
      const seen: unknown[] = []
      for (const place of ['paragraph 1', 'paragraph 2']) {
        const { runs } = Schema.decodeUnknownSync(Words)(await at(place))
        seen.push(runs.map((r) => [r['size'], r['colour'], r['bold']]))
      }
      return seen
    },
    before: [[[16, '#111111', true]], [[20, '#111111', true]]],
    edits: [{ edit: 'setNamedStyle', name: 'Heading 1', text: { size: 18, colour: '#325784' } }],
    after: [[[18, '#325784', true]], [[20, '#325784', true]]],
    invalid: [{ edit: 'setNamedStyle', name: 'Heading 1', basedOn: 'Absent style' }],
  },
]
it('W01 W02 changes, counts and corrects words through the installed client [cap:DO-01] [cap:DO-02] [cap:DO-06] [cap:DO-07] [cap:DO-08] [cap:DO-11]', async () => {
  await withInstalledClient(async (connect) => {
    expect((await travel('sdk', connect, journeys)).map((r) => r.capability)).toContain('DO-11')
  })
}, 240_000)
it('W01 W02 gives agents the same words, counts, corrections and history over HTTP and MCP [cap:DO-01] [cap:DO-02] [cap:DO-06] [cap:DO-07] [cap:DO-08] [cap:DO-11]', async () => {
  const http = await travel('http', connections.http, journeys)
  const mcp = await travel('mcp', connections.mcp, journeys)
  expect(mcp.map((r) => [r.capability, r.operation, r.actual])).toEqual(
    http.map((r) => [r.capability, r.operation, r.actual]),
  )
}, 240_000)
