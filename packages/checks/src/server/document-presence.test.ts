import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import type { Office } from '@office/server'
import { expect, it } from 'vitest'
import { openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { goesLive } from './live-person.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, numberIn, type Caller } from './test-office.ts'

const written = async (who: Caller, into: string): Promise<string> => {
  const id = idIn(await who.do('create', { type: 'document', title: 'Together', in: into }))
  await who.edit(id, [
    {
      edit: 'insertBlocks',
      where: 'end',
      blocks: ['Alpha', 'Bravo charlie', 'Delta'].map((paragraph) => ({ paragraph })),
    },
  ])
  return id
}
const caretOf = async (office: Office, watcher: Caller, id: string, name: string): Promise<string | undefined> => {
  const looking = goesLive(office, watcher, id, 0)
  try {
    return (await looking.next('welcome')).people.find((p) => p.name.startsWith(name))?.place
  } finally {
    looking.leave()
  }
}
it('E05 E01 keeps the caret of another editor beside its word through insertions, a split and a deletion [cap:DO-57]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, office, acme } = files,
      id = await written(boss, acme.shared),
      revision = numberIn(await boss.read(id)),
      one = goesLive(office, boss, id, revision),
      two = goesLive(office, mia, id, revision)
    try {
      await one.next('welcome')
      await two.next('welcome')
      await boss.edit(id, [{ edit: 'setText', at: 'paragraph 2', text: 'Bravo charlie echo' }])
      const [home] = (await one.next('changed')).change.recorded.touched.flatMap((t) =>
        'writes' in t ? [t.writes] : [],
      )
      two.say({ kind: 'here', place: `${home ?? ''}/at_6` })
      const start = await caretOf(office, boss, id, 'mia')
      expect(start).toBe(`${home ?? ''}/at_6`)
      await boss.edit(id, [
        { edit: 'insertBlocks', where: { before: 'paragraph 1' }, blocks: [{ paragraph: 'First' }] },
      ])
      await boss.edit(id, [{ edit: 'replaceText', find: 'Bravo', replacement: 'Before bravo' }])
      const typed = await caretOf(office, boss, id, 'mia')
      expect(typed).toBe(`${home ?? ''}/at_13`)
      await boss.edit(id, [{ edit: 'splitParagraph', at: 'paragraph 3', offset: 13 }])
      const split = await caretOf(office, boss, id, 'mia')
      expect(split).toMatch(/\/at_0$/)
      expect(split).not.toContain(home)
      await boss.edit(id, [{ edit: 'replaceText', find: 'charlie echo', replacement: 'my charlie echo' }])
      await boss.edit(id, [{ edit: 'deleteBlocks', blocks: ['paragraph 4'] }])
      expect(await caretOf(office, boss, id, 'mia')).toBeUndefined()
    } finally {
      one.leave()
      two.leave()
    }
  } finally {
    await files.close()
  }
}, 120_000)

type Connect = (who: Caller) => OfficeActionClient
async function exercise(access: (origin: string) => Connect): Promise<readonly unknown[]> {
  const files = await openFiles()
  try {
    const { boss, mia, office, origin, acme } = files,
      connect = access(origin),
      id = await written(boss, acme.shared),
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
    const outsider = await agentOf((await company(office, 'outside')).boss),
      viewer = await agentOf(await joins(office, acme, 'viewer', 'viewer'))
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
