import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { writtenTogether } from '../documents/written-together.ts'
import { openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, joins, numberIn, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
async function exercise(access: (origin: string) => Connect): Promise<readonly unknown[]> {
  const files = await openFiles()
  try {
    const { boss, mia, office, origin, acme } = files,
      connect = access(origin),
      outsider = await agentOf((await company(office, 'outside')).boss),
      viewer = await agentOf(await joins(office, acme, 'viewer', 'viewer')),
      id = await writtenTogether(boss, acme.shared),
      agent = await agentOf(mia),
      owner = await agentOf(boss),
      client = connect(agent),
      seen: unknown[] = []
    const ask = async (
      who: Caller,
      from: OfficeActionClient,
      command: Parameters<typeof client.act<'session'>>[1]['command'],
      changeId = who.changeId(),
    ) => {
      const answer = await from.act('session', { id, changeId, command })
      seen.push(
        isRefusal(answer)
          ? answer.refused
          : { status: answer.status, sequence: answer.sequence, selection: answer.selection },
      )
      return isRefusal(answer) ? undefined : answer
    }
    const revision = numberIn(await boss.read(id)),
      again = agent.changeId(),
      join = { action: 'join', selection: 'paragraph 2 "charlie"', baseRevision: revision } as const,
      joined = await ask(agent, client, join, again),
      session = joined?.session ?? 'missing'
    await ask(agent, client, join, again)
    await ask(owner, connect(owner), { action: 'observe', session })
    await ask(agent, client, { action: 'join', selection: 'paragraph 1', baseRevision: revision })
    await boss.edit(id, [
      { edit: 'insertBlocks', where: { before: 'paragraph 1' }, blocks: [{ paragraph: 'First' }] },
      { edit: 'replaceText', find: 'Bravo', replacement: 'Before bravo' },
    ])
    await ask(agent, client, { action: 'observe', session })
    await ask(agent, client, {
      action: 'select',
      session,
      sequence: 1,
      selection: 'paragraph 4',
      baseRevision: revision,
    })
    await ask(agent, client, {
      action: 'select',
      session,
      sequence: 1,
      selection: 'paragraph 9',
      baseRevision: revision + 1,
    })
    await ask(agent, client, {
      action: 'select',
      session,
      sequence: 1,
      selection: 'paragraph 4',
      baseRevision: revision + 1,
    })
    await ask(outsider, connect(outsider), join)
    await ask(viewer, connect(viewer), { ...join, baseRevision: revision + 1 })
    const other = await ask(owner, connect(owner), { ...join, selection: 'paragraph 1', baseRevision: revision + 1 })
    seen.push(other?.people?.map((p) => [p.name, p.selection]))
    await boss.edit(id, [{ edit: 'deleteBlocks', blocks: ['paragraph 4'] }])
    await ask(agent, client, { action: 'observe', session })
    await ask(agent, client, { action: 'leave', session, sequence: 2 })
    await ask(agent, client, { action: 'observe', session })
    expect(numberIn(good(await boss.send('fetch', { id, what: 'outline' })))).toBe(revision + 2)
    return seen
  } finally {
    await files.close()
  }
}
const selecting = (sequence: number, selection?: string) => ({ status: 'selecting', sequence, selection })
const expected = [
  selecting(1, 'paragraph 2 "charlie"'),
  selecting(1, 'paragraph 2 "charlie"'),
  'not_allowed',
  'again',
  selecting(1, 'paragraph 3 "charlie"'),
  'changed_since',
  'invalid',
  selecting(2, 'paragraph 4'),
  'not_found',
  'not_allowed',
  selecting(1, 'paragraph 1'),
  [['mia (agent)', 'paragraph 4']],
  selecting(2),
  { status: 'left', sequence: 3, selection: undefined },
  'not_allowed',
]
it('E05 E01 shares a document selection of an agent through the installed SDK [cap:DO-57]', async () => {
  expect(await withInstalledClient(async (connect) => exercise(() => connect))).toEqual(expected)
}, 180_000)
it('E05 E01 shares the same document selection over HTTP and MCP [cap:DO-57]', async () => {
  for (const over of [
    (who: Caller, origin: string) => overHttp(who, origin).caller,
    (who: Caller, origin: string) => overMcp(who, origin),
  ])
    expect(
      await exercise((origin) => (who) => actionClient((name, body) => over(who, origin).send(name, body))),
    ).toEqual(expected)
}, 180_000)
