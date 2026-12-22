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
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.drawing' }))
      .operations?.[0]
    const schema = JSON.stringify(info?.schema ?? {})
    record(
      'discover drawing',
      ['allowed', true, true, true],
      [info?.permission, schema.includes('"connectors"'), schema.includes('"replace"'), schema.includes('"ellipse"')],
    )
    const read = async (place: string, who = client) => good(await who.act('fetch', { id, what: 'object', place }))
    const picture = 'picture 1'
    const original = (await read('paragraph 1')).objects?.[0]?.id
    if (original === undefined) throw Error('Missing paragraph')
    const observe = async (who = client) => {
      const result = await read(picture, who)
      const item = result.objects?.find((value) => value.kind === 'picture')
      const view = item?.documentDrawing
      if (view?.kind !== 'canvas') throw Error('Missing drawing geometry')
      const { nodes, connectors } = view.canvas
      const [a, b] = nodes,
        [link] = connectors
      return [
        result.revision,
        view.paragraph === original,
        nodes.length,
        a?.id,
        a?.text,
        a?.box.x,
        b?.text,
        connectors.length,
        link?.from.node,
        link?.from.side,
        link?.to.node,
        link?.to.side,
      ]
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
    function spec(moved: boolean) {
      const nodes = [
        {
          id: 1,
          kind: 'roundRect',
          box: { x: moved ? 15 : 5, y: 6, width: 90, height: 40 },
          text: moved ? 'Sales' : 'Orders',
          fill: 'E5ECFF',
          stroke: '157834',
        },
        {
          id: 5,
          kind: 'ellipse',
          box: { x: 180, y: 6, width: 85, height: 44 },
          text: 'Ship',
          fill: null,
          stroke: '123456',
        },
      ]
      const connectors = [
        { id: 7, from: { node: 1, side: 'right' }, to: { node: 5, side: 'left' }, colour: '002255', arrow: true },
      ]
      return { nodes, connectors }
    }
    const place = { edit: 'drawing', at: 'paragraph 1', change: { kind: 'create', canvas: spec(false) } }
    const change = (canvas: ReturnType<typeof spec>) => ({
      edit: 'drawing',
      at: picture,
      change: { kind: 'replace', canvas },
    })
    const insert = good(client.prepare('edit', await command('paragraph 1', [place])))
    const first = good(await insert.send()),
      again = good(await insert.send())
    if (first.change === undefined) throw Error('Missing drawing change')
    record('retry drawing', [2, 2, true], [first.revision, again.revision, first.change === again.change])
    const initial = [2, true, 2, 1, 'Orders', 5, 'Ship', 1, 1, 'right', 5, 'left']
    record('created diagram', initial, await observe())
    const stale = await command(picture, [change(spec(false))])
    const wrapped = good(await client.act('edit', await command(picture, [change(spec(true))])))
    if (wrapped.change === undefined) throw Error('No moved drawing')
    const moved = [3, true, 2, 1, 'Sales', 15, 'Ship', 1, 1, 'right', 5, 'left']
    record('moved shape', moved, await observe())
    const reject = async (operation: string, reason: string, payload: typeof stale, who = client) => {
      const reply = await who.act('edit', payload)
      record(operation, reason, isRefusal(reply) ? reply.refused : 'accepted')
    }
    await reject('reject stale', 'changed_since', stale)
    await reject(
      'reject detached port',
      'invalid',
      await command(picture, [change(spec(false)), change({ ...spec(true), nodes: spec(true).nodes.slice(1) })]),
    )
    record('rollback canvas', moved, await observe())
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    const basis = await read(picture, viewer)
    record('viewer drawing', moved, await observe(viewer))
    await reject(
      'deny viewer write',
      'not_allowed',
      {
        ...(await command(picture, [change(spec(false))])),
        request: basis.request,
        seen: [basis.seen],
        changeId: person.changeId(),
      },
      viewer,
    )
    good(await client.act('undo', { of: [wrapped.change], changeId: agent.changeId() }))
    record('undo drawing', [4, ...initial.slice(1)], await observe())
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place: picture })
    if (!isRefusal(denied)) throw Error('Foreign picture disclosed')
    expect(denied.message).not.toMatch(/Sales|North/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('DO39_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W01 T13 revises a connector diagram through the installed client [cap:CMD-DOCUMENT-DRAWING] [cap:DO-39]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(11)
  })
}, 120_000)
it('W01 compares document canvas references and permissions on HTTP and MCP [cap:CMD-DOCUMENT-DRAWING] [cap:DO-39]', async () => {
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
