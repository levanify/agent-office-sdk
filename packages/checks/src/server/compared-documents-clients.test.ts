import { actionClient, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { openFiles, sheetWith, textsOf, type Files } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

const opening = 'Revenue grew strongly across every region this year.',
  costs = 'Costs stayed below the annual budget.',
  now = 'Costs stayed below the quarterly budget.',
  hiring = 'A new paragraph about hiring.'
async function plan(who: Caller, title: string, texts: readonly string[], folder?: string): Promise<string> {
  const id = idIn(await who.do('create', { type: 'document', title, in: folder }))
  await who.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: texts.map((paragraph) => ({ paragraph })) }])
  return id
}
async function exercise(
  { office, acme, boss, mia }: Files,
  connect: (who: Caller) => OfficeActionClient,
): Promise<string> {
  const { shared } = acme,
    turn = Math.random().toString(36).slice(2),
    viewer = await joins(office, acme, `vic${turn}`, 'viewer'),
    outsider = (await company(office, `outside${turn}`)).boss,
    left = await plan(boss, 'First', [opening, costs], shared),
    right = await plan(boss, 'Second', [opening, now, hiring], shared),
    agent = await agentOf(boss),
    client = connect(agent),
    ask = { id: left, what: 'comparison', comparedWith: right } as const
  expect(await client.act('fetch', ask)).toMatchObject({
    revision: 1,
    comparedRevision: 1,
    differenceCount: 2,
    differences: [
      {
        category: 'words',
        change: 'changed',
        left: 'paragraph 2',
        right: 'paragraph 2',
        textBefore: costs,
        textAfter: now,
      },
      { category: 'words', change: 'inserted', right: 'paragraph 3', textAfter: hiring },
    ],
  })
  const first = good(await client.act('fetch', { ...ask, limit: 1 }))
  expect(good(await client.act('fetch', { ...ask, limit: 1, after: first.next })).differences).toMatchObject([
    { change: 'inserted' },
  ])
  expect(good(await client.act('fetch', { ...ask, categories: ['layout'] })).differences).toEqual([])
  const wish = { type: 'document', title: 'Compared', in: shared, from: left, comparedWith: right } as const,
    changeId = agent.changeId(),
    made = good(await client.act('create', { ...wish, changeId })),
    id = made.id ?? ''
  expect(good(await client.act('create', { ...wish, changeId }))).toHaveProperty('id', id)
  expect(await mia.send('fetch', { id, what: 'content' })).toHaveProperty('refused', 'not_found')
  const settled = await agent.edit(id, [{ edit: 'reviewChanges', changes: 'all', accept: true }])
  expect(await textsOf(boss, id)).toEqual([opening, now, hiring])
  good(await client.act('undo', { of: [idIn(settled, 'change')], changeId: agent.changeId() }))
  await agent.edit(id, [{ edit: 'reviewChanges', changes: 'all', accept: false }])
  expect(await textsOf(boss, id)).toEqual([opening, costs])
  expect([await textsOf(boss, left), await textsOf(boss, right)]).toEqual([
    [opening, costs],
    [opening, now, hiring],
  ])
  const own = await plan(outsider, 'Own', [opening]),
    book = await sheetWith(boss, 'Book', [[1]], shared)
  for (const [who, input, refused] of [
    [viewer, ask, 'not_allowed'],
    [outsider, ask, 'not_found'],
    [outsider, { ...ask, id: own }, 'not_found'],
    [outsider, { ...ask, comparedWith: own }, 'not_found'],
    [boss, { ...ask, since: 0 }, 'invalid'],
    [boss, { ...ask, what: 'content' }, 'invalid'],
    [boss, { ...ask, comparedWith: book }, 'invalid'],
    [boss, { ...ask, comparedWith: 'up_nothing' }, 'not_found'],
  ] as const)
    expect({ input, ...(await connect(who).act('fetch', input)) }).toMatchObject({ input, refused })
  for (const [who, input, refused] of [
    [viewer, wish, 'not_allowed'],
    [outsider, { type: 'document', title: 'Compared', from: own, comparedWith: right }, 'not_found'],
    [boss, { ...wish, asNew: true }, 'invalid'],
    [boss, { type: 'document', title: 'Compared', in: shared, comparedWith: right }, 'invalid'],
    [boss, { ...wish, type: 'spreadsheet' }, 'invalid'],
  ] as const)
    expect({ input, ...(await connect(who).act('create', { ...input, changeId: who.changeId() })) }).toMatchObject({
      input,
      refused,
    })
  return id
}

it('W01 T14 compares two documents and makes one with tracked changes, for the installed SDK client [cap:DO-61]', async () => {
  const files = await openFiles()
  try {
    expect(await withInstalledClient(async (connect) => exercise(files, connect))).toMatch(/^a_/)
  } finally {
    await files.close()
  }
}, 180_000)
it('W01 T14 compares two documents and makes one with tracked changes, over HTTP and MCP [cap:DO-61]', async () => {
  const files = await openFiles()
  try {
    for (const over of [
      (who: Caller) => overHttp(who, files.origin).caller,
      (who: Caller) => overMcp(who, files.origin),
    ])
      expect(await exercise(files, (who) => actionClient((name, body) => over(who).send(name, body)))).toMatch(/^a_/)
  } finally {
    await files.close()
  }
}, 180_000)
