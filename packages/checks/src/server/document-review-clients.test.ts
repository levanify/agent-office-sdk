import { expect, it } from 'vitest'
import { connections, travel, type Journey } from './document-journey.ts'
import { withInstalledClient } from './installed-client.ts'

const written = ['We sold four units.', 'East sales']
const lines = { edit: 'insertBlocks', where: 'end', blocks: written.map((paragraph) => ({ paragraph })) }
const suggested = [
  { edit: 'setText', at: 'paragraph 1', tracked: true, part: { find: 'four' }, text: 'five' },
  { edit: 'setText', at: 'paragraph 2', tracked: true, part: { find: 'East ' }, text: '' },
]
const review: Journey['look'] = async (_at, { texts, outline }) => ({
  texts: await texts(),
  changes: (await outline()).filter((title) => title.startsWith('Tracked: ')).length,
})
const heading = (paragraph: string) => ({ paragraph, named: 'Heading 1' })
const journeys: readonly Journey[] = [
  {
    id: 'DO-15',
    relies: { theirs: 'paragraph 7' },
    given: [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [heading('Scope'), { paragraph: 'What we count' }, heading('Method'), { paragraph: 'How we count' }],
      },
      { edit: 'insertContents', where: 'start', title: '' },
    ],
    look: async (_at, { texts }) => texts(),
    before: ['Scope\t1', 'Method\t1', 'Scope', 'What we count', 'Method', 'How we count'],
    edits: [{ edit: 'moveBlocks', blocks: ['Method'], where: { before: 'Scope' } }, { edit: 'updateContents' }],
    after: ['Method\t1', 'Scope\t1', 'Method', 'Scope', 'What we count', 'How we count'],
    invalid: [
      { edit: 'updateContents', contents: 'contents 4' },
      { edit: 'updateContents', from: 3, to: 1 },
    ],
  },
  {
    id: 'DO-60',
    named: 'suggest',
    relies: { theirs: 'paragraph 3' },
    given: [lines],
    look: review,
    before: { texts: written, changes: 0 },
    edits: suggested,
    after: { texts: ['We sold five units.', 'sales'], changes: 3 },
    readers: { texts: ['We sold five units.', 'sales'], changes: 0 },
    invalid: [{ edit: 'reviewChanges', changes: ['paragraph 9'], accept: true }],
  },
  {
    id: 'DO-60',
    named: 'decide',
    relies: { theirs: 'paragraph 3' },
    given: [lines, ...suggested],
    look: review,
    before: { texts: ['We sold five units.', 'sales'], changes: 3 },
    edits: [
      { edit: 'reviewChanges', changes: ['paragraph 1'], accept: true },
      { edit: 'reviewChanges', changes: ['paragraph 2'], accept: false },
    ],
    after: { texts: ['We sold five units.', 'East sales'], changes: 0 },
    invalid: [{ edit: 'reviewChanges', changes: 'some', accept: true }],
  },
]
it('W06 W07 refreshes contents, suggests changes and decides them through the installed client [cap:DO-15] [cap:DO-60]', async () => {
  await withInstalledClient(async (connect) => {
    expect((await travel('sdk', connect, journeys)).map((r) => r.capability)).toContain('DO-60')
  })
}, 240_000)
it('W06 W07 gives agents the same contents, suggestions, decisions and history over HTTP and MCP [cap:DO-15] [cap:DO-60]', async () => {
  const http = await travel('http', connections.http, journeys)
  const mcp = await travel('mcp', connections.mcp, journeys)
  expect(mcp.map((r) => [r.capability, r.operation, r.actual])).toEqual(
    http.map((r) => [r.capability, r.operation, r.actual]),
  )
}, 240_000)
