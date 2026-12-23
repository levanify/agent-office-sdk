import { expect, it } from 'vitest'
import { connections, travel, type Journey } from './document-journey.ts'
import { withInstalledClient } from './installed-client.ts'

const lines = [
  { edit: 'insertBlocks', where: 'end', blocks: ['Net sales', 'Cost of sales'].map((paragraph) => ({ paragraph })) },
  { edit: 'setNamedStyle', name: 'Normal', style: { spaceBefore: 0, spaceAfter: 8, lineSpacing: 1.25 } },
]
const set = (style: Readonly<Record<string, unknown>>, at = 'paragraph 1') => ({ edit: 'setParagraphStyle', at, style })
const plain = {
  style: 'Normal',
  align: 'left',
  indent: 0,
  firstLine: 0,
  spaceBefore: 0,
  spaceAfter: 8,
  lineSpacing: 1.25,
}
const both: Journey['look'] = async (at) => [
  (await at('paragraph 1'))['documentParagraph'],
  (await at('paragraph 2'))['documentParagraph'],
]
const line = { width: 1.5, colour: '#325784' }
const tabs = [
  { at: 90, align: 'decimal' },
  { at: 300, align: 'right', leader: 'dot' },
]
const journeys: readonly Journey[] = [
  {
    id: 'DO-03',
    given: lines,
    look: both,
    before: [plain, plain],
    edits: [set({ align: 'justified', indent: 36, hanging: 18 })],
    after: [{ ...plain, align: 'justified', indent: 36, firstLine: -18 }, plain],
    invalid: [set({ align: 'middle' }), set({ indent: 'deep' })],
  },
  {
    id: 'DO-04',
    given: lines,
    look: both,
    before: [plain, plain],
    edits: [set({ spaceBefore: 6, lineSpacing: { points: 20 } })],
    after: [{ ...plain, spaceBefore: 6, lineSpacing: { points: 20 } }, plain],
    invalid: [set({ spaceAfter: -3 }), set({ lineSpacing: 0 })],
  },
  {
    id: 'DO-05',
    given: lines,
    look: both,
    before: [plain, plain],
    edits: [set({ fill: '#DDEEFF', lineAbove: line, lineLeft: { ...line, dash: 'double' }, lineBetween: line })],
    after: [
      {
        ...plain,
        fill: '#DDEEFF',
        lines: {
          above: { ...line, kind: 'single' },
          left: { ...line, kind: 'double' },
          between: { ...line, kind: 'single' },
        },
      },
      plain,
    ],
    invalid: [set({ fill: 'blueish' }), set({ lineAbove: { ...line, width: -1 } })],
  },
  {
    id: 'DO-09',
    given: lines,
    look: both,
    before: [plain, plain],
    edits: [set({ tabs: tabs.toReversed() })],
    after: [{ ...plain, tabs }, plain],
    invalid: [set({ tabs: [{ at: 90, align: 'diagonal' }] }), set({ tabs: [{ at: -5, align: 'left' }] })],
  },
  {
    id: 'DO-22',
    given: lines,
    look: both,
    before: [plain, plain],
    edits: [set({ keepWithNext: true, keepLinesTogether: true, widowControl: false, startOnNewPage: true })],
    after: [
      { ...plain, keepWithNext: true, keepLinesTogether: true, widowControl: false, startOnNewPage: true },
      plain,
    ],
    invalid: [set({ keepWithNext: 'always' })],
  },
]

it('W01 W04 sets and reads paragraph layout through the installed client [cap:DO-03] [cap:DO-04] [cap:DO-05] [cap:DO-09] [cap:DO-22]', async () => {
  await withInstalledClient(async (connect) => {
    expect((await travel('sdk', connect, journeys)).map((r) => r.capability)).toContain('DO-22')
  })
}, 240_000)
it('W01 W04 gives agents the same paragraph layout, refusals and history over HTTP and MCP [cap:DO-03] [cap:DO-04] [cap:DO-05] [cap:DO-09] [cap:DO-22]', async () => {
  const http = await travel('http', connections.http, journeys)
  const mcp = await travel('mcp', connections.mcp, journeys)
  expect(mcp.map((r) => [r.capability, r.operation, r.actual])).toEqual(
    http.map((r) => [r.capability, r.operation, r.actual]),
  )
}, 240_000)
