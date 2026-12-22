import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (agent: Caller, origin: string) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', connect: Connect) {
  const files = await openFiles()
  try {
    const { boss, origin } = files
    const agent = await agentOf(boss)
    const client = connect(agent, origin)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Workflow', in: files.acme.shared }))
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly actual: unknown
      readonly expected: unknown
    }[] = []
    function record(operation: string, expected: unknown, actual: unknown) {
      expect(actual).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }

    await boss.edit(id, [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: ['Read', 'Group', 'Net sales'].map((paragraph) => ({ paragraph })),
      },
    ])
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.bookmark' }))
      .operations?.[0]
    record(
      'discover bookmarks',
      ['allowed', true, true],
      [
        info?.permission,
        JSON.stringify(info?.schema ?? {}).includes('"rename"'),
        JSON.stringify(info?.schema ?? {}).includes('"part"'),
      ],
    )
    const read = async (place: string, who = client) =>
      good(await who.act('fetch', { id, what: 'object', place })).objects ?? []
    const inspect = async (who = client) =>
      (await read('bookmarks', who)).map((item) => {
        const note = item.bookmark
        if (!note) throw Error('Missing bookmark')
        const links = note.links.map((link) => [link.from, link.to])
        return note.missing ? [note.name, 'missing', links] : [note.name, item.text, note.from, note.to, links]
      })
    const command = async (
      edits: readonly (Readonly<Record<string, unknown>> & { readonly edit: string })[],
      who = client,
    ) => {
      const base = good(await who.act('fetch', { id, what: 'outline' }))
      return {
        id,
        exactRevision: true,
        baseRevision: base.revision,
        request: base.request,
        seen: [base.seen],
        changeId: agent.changeId(),
        edits: [...edits],
      }
    }

    const make = { edit: 'bookmark', name: 'Sales', at: 'paragraph 3', part: { find: 'sales' } }
    const link = { edit: 'setHyperlink', at: 'paragraph 1', to: 'bookmark Sales' }
    const update = { edit: 'bookmark', name: 'Sales', rename: 'Turnover' }
    const remove = { edit: 'bookmark', name: 'Turnover', rename: null }
    const insert = good(client.prepare('edit', await command([make, link])))
    const first = good(await insert.send()),
      again = good(await insert.send())
    if (first.change === undefined) throw Error('Missing change')
    record('retry named target and link', [2, 2, true], [first.revision, again.revision, first.change === again.change])
    const before = [['Sales', 'sales', 4, 9, [[0, 4]]]]
    record('list target with inbound range', before, await inspect())
    const initial = (await read('bookmark Sales'))[0]?.bookmark
    if (!initial || initial.missing) throw Error('Target missing')
    const stale = await command([update])
    good(await client.act('edit', await command([{ edit: 'moveBlocks', blocks: ['paragraph 3'], where: 'start' }])))
    const reject = async (operation: string, reason: string, payload: typeof stale, who = client) => {
      const reply = await who.act('edit', payload)
      record(operation, reason, isRefusal(reply) ? reply.refused : 'accepted')
    }

    await reject('stale destination', 'changed_since', stale)
    await reject('duplicate name', 'invalid', await command([update, { ...make, name: 'TURNOVER', at: 'paragraph 1' }]))
    record('no partial rename', before, await inspect())
    good(await client.act('edit', await command([update])))
    const series = [['Turnover', 'sales', 4, 9, [[0, 4]]]]
    record('retarget after move', series, await inspect())
    const current = (await read('bookmark Turnover'))[0]?.bookmark
    if (!current || current.missing) throw Error('Renamed target missing')
    record(
      'stable pair and hyperlink',
      [true, true, true, true],
      [
        current.mark === initial.mark,
        current.first === initial.first,
        current.first === (await read('paragraph 1'))[0]?.id,
        current.links[0]?.block === (await read('paragraph 2'))[0]?.id,
      ],
    )
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    record('viewer names stay private', [], await inspect(viewer))
    const hidden = await viewer.act('fetch', { id, what: 'object', place: 'bookmark Turnover' })
    record('private name lookup', 'invalid', isRefusal(hidden) ? hidden.refused : 'disclosed')
    await reject(
      'viewer cannot edit',
      'not_allowed',
      { ...(await command([remove], viewer)), changeId: person.changeId() },
      viewer,
    )

    const removed = good(await client.act('edit', await command([remove])))
    if (removed.change === undefined) throw Error('Missing removal')
    record('signal deleted destination', [['Turnover', 'missing', [[0, 4]]]], await inspect())
    await reject(
      'link to missing destination',
      'invalid',
      await command([{ ...link, at: 'paragraph 3', to: 'bookmark Turnover' }]),
    )
    good(await client.act('undo', { of: [removed.change], changeId: agent.changeId() }))
    record('undo restores link', series, await inspect())
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place: 'bookmarks' })
    if (!isRefusal(denied)) throw Error('Foreign bookmark disclosed')
    expect(denied.message).not.toMatch(/Turnover|Sales|Read|Net sales/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('DO46_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W09 T13 edits and inspects a renamed Word bookmark through the installed client [cap:CMD-DOCUMENT-BOOKMARK] [cap:DO-46]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(15)
  })
}, 120_000)
it('W09 compares inbound links and Word bookmark deletion on HTTP and MCP [cap:CMD-DOCUMENT-BOOKMARK] [cap:DO-46]', async () => {
  const http = await compare('http', (agent, origin) => {
    const caller = overHttp(agent, origin).caller
    return actionClient((name, body) => caller.send(name, body))
  })
  const mcp = await compare('mcp', (agent, origin) => {
    const caller = overMcp(agent, origin)
    return actionClient((name, body) => caller.send(name, body))
  })
  expect(http).toEqual(mcp)
}, 120_000)
