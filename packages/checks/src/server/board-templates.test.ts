import { join } from 'node:path'
import { actionClient, type OfficeActionClient } from '@office/core'
import { ownList, startServer, type Office } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { agentOf, company, emailOf, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'

type Connect = (who: Caller) => OfficeActionClient
const rejected = z.object({ refused: z.string() })
type Observe = (operation: string, expected: unknown, actual: unknown) => void

async function exercise(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Connect) {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const address = 'http://127.0.0.1:' + port,
    current = await ownList()
  const declared = Object.fromEntries(
    ['addFrame', 'reparentFrame', 'hideFrame', 'renameFrame'].map((name) => ['edit board ' + name, '2026-12-21']),
  )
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
  let service: Office | undefined
  const close = async () => {
    await service?.close()
    await place.drop()
  }
  try {
    service = await start()
    const team = await company(service, 'layout'),
      editor = await agentOf(team.boss)
    const viewer = await agentOf(await joins(service, team, 'reader', 'viewer'))
    const outsider = await agentOf((await company(service, 'separate')).boss)
    const connect = via(address)
    const client = (who: Caller) => {
      if (!service) throw Error('Missing open service')
      return connect(who.on(service))
    }
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    const record: Observe = (operation, expected, actual) => {
      expect(actual).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const id = idIn(await team.boss.do('create', { type: 'board', title: 'Layout', in: team.shared }))
    const root = { edit: 'addFrame', label: 'Milestone', x: 40, y: 70, width: 220, height: 180, clip: true }
    await team.boss.edit(id, [root, { ...root, label: 'Step', x: 55, y: 80, width: 50, height: 60 }])
    const outline = async (who: Caller, file: string) =>
      good(await client(who).act('fetch', { id: file, what: 'outline' }))
    const inspect = async (who: Caller, file: string) =>
      good(await client(who).act('fetch', { id: file, what: 'object' }))
    const keys = async (who: Caller, file: string) =>
      z.tuple([z.string(), z.string()]).parse((await inspect(who, file)).objects?.map((item) => item.id))
    const [a, b] = await keys(editor, id)
    await team.boss.edit(id, [
      { edit: 'reparentFrame', id: b, parent: a },
      { edit: 'hideFrame', id: b, hidden: true },
    ])
    const source = await inspect(editor, id)
    record(
      'discover publication',
      true,
      (await outline(viewer, id)).notes?.some((note) => note.includes('boardTemplate')),
    )
    const request = {
      type: 'board' as const,
      from: id,
      title: 'Cycle',
      boardTemplate: { tags: [' Northstar ', 'Teams'] },
      changeId: editor.changeId(),
    }
    const publish = good(client(editor).prepare('create', request))
    const template = idIn(good(await publish.send()))
    record('retry publication', true, idIn(good(await publish.send())) === template)
    record(
      'incompatible retry',
      'invalid',
      rejected.parse(await client(editor).act('create', { ...request, title: 'Wrong' })).refused,
    )
    const locate = async (who: Caller, query: string) =>
      good(await client(who).act('search', { type: 'board', query })).results.map((item) => item.title)
    record('search by tag', ['Cycle'], await locate(editor, 'NORTHSTAR'))
    record('search by title', ['Cycle'], await locate(editor, 'cycle'))
    record('private result', [], await locate(viewer, 'northstar'))
    record('separate tenant', [], await locate(outsider, 'northstar'))
    const instantiate = (who: Caller, into?: string) =>
      client(who).act('create', {
        type: 'board',
        title: 'Started',
        from: template,
        changeId: who.changeId(),
        ...(into === undefined ? {} : { in: into }),
      })
    record('no inherited source access', 'not_found', rejected.parse(await instantiate(viewer)).refused)
    record('tenant denied', 'not_found', rejected.parse(await instantiate(outsider)).refused)
    const info = await outline(editor, template)
    record('explicit tag metadata', true, info.notes?.includes('board.template:{"tags":["Northstar","Teams"]}'))
    const [aa, bb] = await keys(editor, template)
    const before = await inspect(editor, template)
    record('fresh publication ids', 4, new Set([a, b, aa, bb]).size)
    const immutable = await client(editor).act('edit', {
      id: template,
      request: info.request,
      seen: [info.seen],
      baseRevision: info.revision,
      changeId: editor.changeId(),
      edits: [root],
    })
    record('owner cannot mutate template', 'locked', rejected.parse(immutable).refused)
    const email = emailOf(team, 'reader')
    good(
      await team.boss.approve(
        await team.boss.do('share', { id: template, change: { kind: 'give', to: email, role: 'viewer' } }),
      ),
    )
    record('shared search', ['Cycle'], await locate(viewer, 'northstar'))
    record('read only destination', 'not_allowed', rejected.parse(await instantiate(viewer, team.shared)).refused)
    const file = idIn(good(await instantiate(viewer)))
    const [cc, dd] = await keys(viewer, file)
    record('independent clone ids', 6, new Set([a, b, aa, bb, cc, dd]).size)
    record(
      'remapped geometry',
      [
        [40, 70, null, false],
        [55, 80, true, true],
      ],
      (await inspect(viewer, file)).objects?.map(({ frame }) => [
        frame?.x,
        frame?.y,
        frame?.parent === null ? null : frame?.parent === cc,
        frame?.hidden === true,
      ]),
    )
    record(
      'private instance',
      'not_found',
      rejected.parse(await client(editor).act('fetch', { id: file, what: 'outline' })).refused,
    )
    const editable = await outline(viewer, file)
    record(
      'no metadata copied',
      false,
      editable.notes?.some((note) => note.startsWith('board.template:')),
    )
    const renamed = good(
      await client(viewer).act('edit', {
        id: file,
        request: editable.request,
        seen: [editable.seen],
        baseRevision: editable.revision,
        changeId: viewer.changeId(),
        edits: [{ edit: 'renameFrame', id: cc, label: 'Changed' }],
      }),
    )
    record('editable copy', 'Changed', (await inspect(viewer, file)).objects?.[0]?.text)
    good(await client(viewer).act('undo', { of: [idIn(renamed, 'change')], changeId: viewer.changeId() }))
    record('undo affects copy', 'Milestone', (await inspect(viewer, file)).objects?.[0]?.text)
    good(
      await team.boss.approve(await team.boss.do('share', { id: template, change: { kind: 'remove', from: email } })),
    )
    record('revoked reader', 'not_found', rejected.parse(await instantiate(viewer)).refused)
    await service.close()
    service = await start()
    record(
      'private instance survives restart',
      true,
      JSON.stringify(await keys(viewer, file)) === JSON.stringify([cc, dd]),
    )
    record(
      'template unchanged',
      true,
      JSON.stringify((await inspect(editor, template)).objects) === JSON.stringify(before.objects),
    )
    record(
      'source unchanged',
      true,
      JSON.stringify((await inspect(editor, id)).objects) === JSON.stringify(source.objects),
    )
    record(
      'metadata survives restart',
      true,
      (await outline(editor, template)).notes?.includes('board.template:{"tags":["Northstar","Teams"]}'),
    )
    record('removed access after restart', [], await locate(viewer, 'northstar'))
    process.stdout.write('BO07_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await close()
  }
}
it('T13 A02 publishes and instantiates a Board with independent identity and explicit access on the installed client [cap:BO-07] [cap:BO-07-EXT]', async () => {
  await withInstalledClient(async (connect) => expect(await exercise('sdk', () => connect)).toHaveLength(26))
}, 120000)
it('T13 A02 enforces Board template permissions and retries across restart with HTTP and MCP [cap:BO-07] [cap:BO-07-EXT]', async () => {
  const http = await exercise(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await exercise(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120000)
