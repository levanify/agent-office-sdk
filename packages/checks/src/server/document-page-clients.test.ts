import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { besides, connections, travel, type Journey } from './document-journey.ts'
import { withInstalledClient } from './installed-client.ts'

const report = [
  { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Cover' }, { paragraph: 'Annex' }] },
  {
    edit: 'setSection',
    section: 'all',
    paper: 'A4',
    margins: { left: 72, right: 72, top: 60, bottom: 60, header: 36, footer: 36 },
  },
  { edit: 'insertBreak', where: { before: 'paragraph 2' }, kind: 'section' },
]
const Begins = Schema.Struct({ number: Schema.Finite, starts: Schema.String })
const relies = { mine: 'Page setup of section 2', theirs: 'paragraph 1' }
const beside = { edit: 'setText', at: 'paragraph 1', text: besides }
const annex = (style: Readonly<Record<string, unknown>>) => ({ edit: 'setSection', section: 'section 2', ...style })
const look =
  (...names: readonly string[]): Journey['look'] =>
  async (at) => {
    const seen: unknown[] = []
    for (const section of ['section 1', 'section 2']) {
      const facts = (await at(`Page setup of ${section}`))['documentSection']
      if (typeof facts !== 'object' || facts === null) throw new Error(`No settings for ${section}`)
      seen.push(Object.fromEntries(Object.entries(facts).filter(([name]) => names.includes(name))))
    }
    return seen
  }
const upright = { paper: { width: 595.3, height: 841.9 }, direction: 'portrait' }
const margins = { left: 72, right: 72, top: 60, bottom: 60, header: 36, footer: 36 }
const edges = { margins, gutter: 0, mirrored: true }
const oneColumn = { columns: [{ width: 451.3, after: 0 }], columnLine: false }
const usual = { kind: 'header', pages: 'others', text: 'Usual', inherited: false }
const journeys: readonly Journey[] = [
  {
    id: 'DO-17',
    beside,
    relies,
    given: report,
    look: look('paper', 'direction'),
    before: [upright, upright],
    edits: [annex({ direction: 'landscape' })],
    after: [upright, { paper: { width: 841.9, height: 595.3 }, direction: 'landscape' }],
    invalid: [annex({ paper: 'A9' }), { edit: 'setSection', section: 'section 7', direction: 'landscape' }],
  },
  {
    id: 'DO-18',
    beside,
    relies,
    given: [...report, { edit: 'setSection', section: 'all', mirror: true }],
    look: look('margins', 'gutter', 'mirrored'),
    before: [edges, edges],
    edits: [annex({ margins: { left: 90, header: 20 }, gutter: 18 })],
    after: [edges, { margins: { ...margins, left: 90, header: 20 }, gutter: 18, mirrored: true }],
    invalid: [annex({ margins: { left: -4 } })],
  },
  {
    id: 'DO-19',
    beside: { ...beside, at: 'paragraph 3' },
    relies: { mine: 'paragraph 2', theirs: 'paragraph 3' },
    given: report.slice(0, 2),
    look: async (at) => {
      const { starts, number } = Schema.decodeUnknownSync(Begins)(
        (await at('Page setup of paragraph 2'))['documentSection'],
      )
      return { number, starts }
    },
    before: { number: 1, starts: 'next page' },
    edits: [{ edit: 'insertBreak', where: { before: 'paragraph 2' }, kind: 'section', starts: 'odd page' }],
    after: { number: 2, starts: 'odd page' },
    invalid: [{ edit: 'insertBreak', where: { before: 'paragraph 9' }, kind: 'section' }],
  },
  {
    id: 'DO-21',
    beside,
    relies,
    given: [...report, { edit: 'setHeaderFooter', section: 'all', kind: 'header', content: [{ paragraph: 'Usual' }] }],
    look: look('runningHeads'),
    before: [{ runningHeads: [usual] }, { runningHeads: [usual] }],
    edits: [
      {
        edit: 'setHeaderFooter',
        section: 'section 2',
        kind: 'header',
        pages: 'first',
        content: [{ paragraph: 'Opening' }],
      },
    ],
    after: [{ runningHeads: [usual] }, { runningHeads: [usual, { ...usual, pages: 'first', text: 'Opening' }] }],
    invalid: [{ edit: 'setHeaderFooter', section: 'section 2', kind: 'margin', content: [{ paragraph: 'x' }] }],
  },
  {
    id: 'DO-21',
    named: 'link',
    beside,
    relies,
    given: [
      ...report,
      { edit: 'setHeaderFooter', section: 'section 1', kind: 'header', content: [{ paragraph: 'Usual' }] },
      { edit: 'setHeaderFooter', section: 'section 2', kind: 'header', content: [{ paragraph: 'Annex only' }] },
    ],
    look: look('runningHeads'),
    before: [{ runningHeads: [usual] }, { runningHeads: [{ ...usual, text: 'Annex only' }] }],
    edits: [{ edit: 'setHeaderFooter', section: 'section 2', kind: 'header', content: 'previous' }],
    after: [{ runningHeads: [usual] }, { runningHeads: [{ ...usual, inherited: true }] }],
    invalid: [{ edit: 'setHeaderFooter', section: 'section 1', kind: 'header', content: 'previous' }],
  },
  {
    id: 'DO-24',
    beside,
    relies,
    given: report,
    look: look('pageNumbers'),
    before: [{ pageNumbers: { look: '1' } }, { pageNumbers: { look: '1' } }],
    edits: [{ edit: 'setPageNumbers', section: 'section 2', look: 'i', start: 4 }],
    after: [{ pageNumbers: { look: '1' } }, { pageNumbers: { look: 'i', start: 4 } }],
    invalid: [{ edit: 'setPageNumbers', section: 'section 2', look: 'roman' }],
  },
  {
    id: 'DO-25',
    beside,
    relies: { ...relies, mine: 'paragraph 2' },
    given: report,
    look: async (at) => [
      (await at('paragraph 1'))['lineNumbers'] ?? null,
      (await at('paragraph 2'))['lineNumbers'] ?? null,
    ],
    before: [null, null],
    edits: [annex({ lineNumbers: { start: 7, step: 2, restart: 'section' } })],
    after: [null, { start: 7, step: 2, restart: 'section', suppressed: false }],
    invalid: [annex({ lineNumbers: { start: 7, step: 0, restart: 'section' } })],
  },
  {
    id: 'DO-20',
    beside,
    relies,
    given: [...report, annex({ columns: 2, between: 31.3 })],
    look: look('columns', 'columnLine'),
    before: [
      oneColumn,
      {
        columns: [
          { width: 210, after: 31.3 },
          { width: 210, after: 0 },
        ],
        columnLine: false,
      },
    ],
    edits: [annex({ columns: [{ width: 300, after: 20 }, { width: 131 }], line: true })],
    after: [
      oneColumn,
      {
        columns: [
          { width: 300, after: 20 },
          { width: 131, after: 0 },
        ],
        columnLine: true,
      },
    ],
    invalid: [annex({ columns: 0 }), annex({ columns: [{ width: 300 }] })],
  },
]
it('W04 W05 sets and reads page setup through the installed client [cap:DO-17] [cap:DO-18] [cap:DO-19] [cap:DO-20] [cap:DO-21] [cap:DO-24] [cap:DO-25]', async () => {
  await withInstalledClient(async (connect) => {
    expect((await travel('sdk', connect, journeys)).map((r) => r.capability)).toContain('DO-24')
  })
}, 240_000)
it('W04 W05 gives agents the same page setup, refusals and history over HTTP and MCP [cap:DO-17] [cap:DO-18] [cap:DO-19] [cap:DO-20] [cap:DO-21] [cap:DO-24] [cap:DO-25]', async () => {
  const http = await travel('http', connections.http, journeys)
  const mcp = await travel('mcp', connections.mcp, journeys)
  expect(mcp.map((r) => [r.capability, r.operation, r.actual])).toEqual(
    http.map((r) => [r.capability, r.operation, r.actual]),
  )
}, 240_000)
