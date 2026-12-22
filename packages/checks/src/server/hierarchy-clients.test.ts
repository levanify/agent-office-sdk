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
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'North sales increased' }] }])
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.diagram' }))
      .operations?.[0]
    const schema = JSON.stringify(info?.schema ?? {})
    record(
      'discover diagram',
      ['allowed', true, true, true],
      [info?.permission, schema.includes('"nodes"'), schema.includes('"move"'), schema.includes('"layout"')],
    )
    const read = async (place: string, who = client) => good(await who.act('fetch', { id, what: 'object', place }))
    const picture = 'picture 1'
    const observe = async (who = client) => {
      const result = await read(picture, who)
      const item = result.objects?.find((o) => o.kind === 'picture')
      const diagram = item?.diagram
      if (!diagram) throw Error('Missing hierarchy')
      return [result.revision, diagram.layout, diagram.nodes.map((n) => [n.id, n.parent, n.text])]
    }
    const command = async (
      place: string,
      edits: readonly (Readonly<Record<string, unknown>> & { readonly edit: string })[],
    ) => {
      const base = await read(place)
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
    const place = {
      edit: 'diagram',
      at: 'paragraph 1',
      change: {
        action: 'create',
        width: 300,
        height: 144,
        layout: 'down',
        nodes: [
          { id: 10, parent: null, text: 'Head' },
          { id: 20, parent: 10, text: 'Paris' },
          { id: 30, parent: 10, text: 'London' },
          { id: 40, parent: 20, text: 'Sales' },
        ],
      },
    }
    const change = (entry: Readonly<Record<string, unknown>>) => ({ edit: 'diagram', at: picture, change: entry })
    const insert = good(client.prepare('edit', await command('paragraph 1', [place])))
    const first = good(await insert.send()),
      again = good(await insert.send())
    if (first.change === undefined) throw Error('Missing diagram change')
    record('retry diagram', [2, 2, true], [first.revision, again.revision, first.change === again.change])
    const initial = [
      2,
      'down',
      [
        [10, null, 'Head'],
        [20, 10, 'Paris'],
        [40, 20, 'Sales'],
        [30, 10, 'London'],
      ],
    ]
    record('created graph', initial, await observe())
    const rename = change({ action: 'rename', id: 40, text: 'Retail' })
    const stale = await command(picture, [rename])
    const wrapped = good(
      await client.act(
        'edit',
        await command(picture, [
          change({ action: 'move', id: 20, parent: 30, index: 0 }),
          rename,
          change({ action: 'layout', layout: 'right' }),
        ]),
      ),
    )
    if (wrapped.change === undefined) throw Error('Missing hierarchy change')
    const moved = [
      3,
      'right',
      [
        [10, null, 'Head'],
        [30, 10, 'London'],
        [20, 30, 'Paris'],
        [40, 20, 'Retail'],
      ],
    ]
    record('move branch, rename leaf and reflow', moved, await observe())
    const reject = async (operation: string, reason: string, payload: typeof stale, who = client) => {
      const reply = await who.act('edit', payload)
      record(operation, reason, isRefusal(reply) ? reply.refused : 'accepted')
    }
    await reject('reject stale', 'changed_since', stale)
    await reject(
      'reject parent cycle',
      'invalid',
      await command(picture, [
        change({ action: 'remove', id: 40 }),
        change({ action: 'move', id: 30, parent: 20, index: 0 }),
      ]),
    )
    record('restore subtree after rollback', moved, await observe())
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    const basis = await read(picture, viewer)
    record('viewer diagram', moved, await observe(viewer))
    await reject(
      'deny viewer write',
      'not_allowed',
      {
        ...(await command(picture, [rename])),
        request: basis.request,
        seen: [basis.seen],
        changeId: person.changeId(),
      },
      viewer,
    )
    good(await client.act('undo', { of: [wrapped.change], changeId: agent.changeId() }))
    record('undo diagram', [4, ...initial.slice(1)], await observe())
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place: picture })
    if (!isRefusal(denied)) throw Error('Foreign picture disclosed')
    expect(denied.message).not.toMatch(/Retail|Paris|Sales|North/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('DO40_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W01 T13 reparents a Word hierarchy through the installed client [cap:CMD-DOCUMENT-DIAGRAM] [cap:DO-40]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(11)
  })
}, 120_000)
it('W01 compares Word diagram nodes and permissions on HTTP and MCP [cap:CMD-DOCUMENT-DIAGRAM] [cap:DO-40]', async () => {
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
