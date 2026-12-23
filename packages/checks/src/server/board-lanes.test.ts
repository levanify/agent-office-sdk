import { join } from 'node:path'
import { actionClient, type OfficeActionClient } from '@office/core'
import { ownList, startServer, type Office } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
const rejected = z.object({ refused: z.string() })
async function exercise(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Connect) {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const address = 'http://127.0.0.1:' + port
  const current = await ownList()
  const names = ['addFrame', 'reparentFrame', 'resizeLane']
  const declared = Object.fromEntries(names.map((name) => ['edit board ' + name, '2026-12-21']))
  const start = async () =>
    (
      await startServer({
        database: { owner: place.database.owner, password: place.database.password },
        files: join(place.folder, 'files'),
        record: join(place.folder, 'record'),
        host: '127.0.0.1',
        address,
        port,
        boardFrames: true,
        announced: { ...current, announced: { ...current.announced, ...declared } },
      })
    ).office
  let office: Office | undefined
  try {
    office = await start()
    const connect = via(address)
    const team = await company(office, 'lanes'),
      editor = await agentOf(team.boss)
    const viewer = await agentOf(await joins(office, team, 'reader', 'viewer'))
    const second = await agentOf(await joins(office, team, 'other', 'editor'))
    const outsider = await agentOf((await company(office, 'separate')).boss)
    const client = connect(editor)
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
    const id = idIn(await team.boss.do('create', { type: 'board', title: 'Delivery', in: team.shared }))
    const lane = { edit: 'addFrame', x: -30, y: 20, width: 100, height: 100, label: 'Start', clip: true }
    await team.boss.edit(id, [
      lane,
      { ...lane, y: 120, label: 'Finish' },
      { ...lane, y: 130, x: 0, label: 'Detail', width: 30, height: 40 },
    ])
    const parts = good(await client.act('fetch', { id, what: 'object' })).objects
    const [a, b, c] = z.tuple([z.string(), z.string(), z.string()]).parse(parts?.map((p) => p.id))
    await team.boss.edit(id, [{ edit: 'reparentFrame', id: c, parent: b }])
    const operation = 'board.resizeLane'
    const ask = { id, what: 'capabilities', place: operation } as const
    const option = good(await client.act('fetch', ask)).operations?.[0]
    const readOnly = good(await connect(viewer).act('fetch', ask)).operations?.[0]
    record(
      'discover',
      [operation, 'allowed', true, 'denied'],
      [option?.id, option?.permission, option?.schema !== undefined, readOnly?.permission],
    )
    record('tenant', 'not_found', rejected.parse(await connect(outsider).act('fetch', ask)).refused)
    const resize = { edit: 'resizeLane', axis: 'y', lanes: [a, b], index: 0, size: 130, minimum: 20 }
    const proposal = async (who: Caller, size: number) => {
      const view = good(await connect(who).act('fetch', { id, what: 'outline' }))
      return {
        id,
        request: view.request,
        seen: [view.seen],
        baseRevision: view.revision,
        exactRevision: true,
        edits: [{ ...resize, size }],
        changeId: who.changeId(),
      }
    }
    async function inspect(who: Caller) {
      const reply = good(await connect(who).act('fetch', { id, what: 'object' }))
      const objects = reply.objects ?? []
      expect(objects.map((o) => o.id)).toEqual([a, b, c])
      return [
        reply.revision,
        objects.map(({ frame }) => [
          frame?.y,
          frame?.height,
          frame?.local?.y,
          frame?.paint?.bottom,
          frame?.parent === b,
        ]),
      ]
    }
    const before = [
      [20, 100, 20, 120, false],
      [120, 100, 120, 220, false],
      [130, 40, 10, 170, true],
    ]
    const after = [
      [20, 130, 20, 150, false],
      [150, 70, 150, 220, false],
      [160, 40, 10, 200, true],
    ]
    record(
      'viewer',
      'not_allowed',
      rejected.parse(await connect(viewer).act('edit', await proposal(viewer, 130))).refused,
    )
    record('member overhang', 'invalid', rejected.parse(await client.act('edit', await proposal(editor, 151))).refused)
    record('minimum', 'invalid', rejected.parse(await client.act('edit', await proposal(editor, 19))).refused)
    record('unchanged', [2, before], await inspect(second))
    const stale = await proposal(second, 120)
    const pending = good(client.prepare('edit', await proposal(editor, 130)))
    const saved = good(await pending.send()),
      again = good(await pending.send()),
      change = idIn(saved, 'change')
    record('retry', [3, 3, true], [saved.revision, again.revision, again.change === change])
    record('competing divider', 'changed_since', rejected.parse(await connect(second).act('edit', stale)).refused)
    record('viewer geometry', [3, after], await inspect(viewer))
    await office.close()
    office = await start()
    const back = editor.on(office)
    record('worker restart', [3, after], await inspect(back))
    record('undo', 'done', good(await connect(back).act('undo', { of: [change], changeId: back.changeId() })).status)
    record('restored members', [4, before], await inspect(viewer.on(office)))
    process.stdout.write('BO03_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await office?.close()
    await place.drop()
  }
}
it('T13 A02 resizes announced swimlanes with an installed client across a worker restart [cap:BO-03] [cap:CMD-BOARD-RESIZE-LANE]', async () => {
  await withInstalledClient(async (connect) => expect(await exercise('sdk', () => connect)).toHaveLength(12))
}, 120_000)
it('T16 A02 resizes announced swimlanes over HTTP and MCP across worker restarts [cap:BO-03] [cap:CMD-BOARD-RESIZE-LANE]', async () => {
  const http = await exercise(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await exercise(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120_000)
