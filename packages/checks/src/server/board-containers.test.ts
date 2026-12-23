import { actionClient, type OfficeActionClient } from '@office/core'
import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
type Agent = { readonly who: Caller; readonly client: OfficeActionClient }
type Edit = { readonly edit: string; readonly [key: string]: unknown }
const root = { edit: 'addFrame', x: -20, y: 10, width: 200, height: 100, label: 'Root', clip: true }
const detail = { ...root, x: 130, y: 70, width: 80, height: 60, label: 'Detail' }
const initial = ['Root', null, -20, 10, -20, 10, -20, 10, 180, 110]
const free = ['Detail', null, 130, 70, 130, 70, 130, 70, 210, 130]
const attached = ['Detail', 'Root', 130, 70, 150, 60, 130, 70, 180, 110]

async function proposal({ who, client }: Agent, id: string, edit: Edit) {
  const read = good(await client.act('fetch', { id, what: 'outline' }))
  return {
    id,
    request: read.request,
    seen: [read.seen],
    baseRevision: read.revision,
    exactRevision: true,
    changeId: who.changeId(),
    edits: [edit],
  }
}

async function inspect({ client }: Agent, id: string) {
  const reply = good(await client.act('fetch', { id, what: 'object' }))
  const entries = reply.objects ?? []
  const names = new Map(entries.map((item) => [item.id, item.text]))
  const rows = entries.map(({ text, frame }) => {
    if (!frame?.local || !frame.paint) throw Error('The visible frame must include local and painted geometry')
    const { parent, x, y, local, paint } = frame
    return [
      text,
      parent === null ? null : names.get(parent),
      x,
      y,
      local.x,
      local.y,
      paint.left,
      paint.top,
      paint.right,
      paint.bottom,
    ]
  })
  return { ids: entries.map((item) => item.id), rows, revision: reply.revision }
}

async function compare(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Connect) {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const origin = 'http://127.0.0.1:' + port,
    connect = via(origin)
  const start = () => openOffice(place, { types: [boardFrames()], origin })
  let office = start()
  try {
    await office.listen({ port })
    const team = await company(office, 'frames')
    const account = async (caller: Caller) => {
      const agent = await agentOf(caller)
      return () => {
        const who = agent.on(office)
        return { who, client: connect(who) }
      }
    }
    const editor = await account(team.boss),
      other = await account(await joins(office, team, 'second', 'editor'))
    const reader = await account(await joins(office, team, 'reader', 'viewer'))
    const outside = await account((await company(office, 'elsewhere')).boss)
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const refused = (operation: string, expected: string, answer: unknown) =>
      record(operation, expected, z.object({ refused: z.string() }).parse(answer).refused)
    const verify: (() => Promise<void>)[] = []
    for (const name of ['addFrame', 'renameFrame', 'moveFrame', 'reparentFrame', 'detach']) {
      const id = idIn(await team.boss.do('create', { type: 'board', title: name, in: team.shared }))
      const adding = name === 'addFrame',
        linking = name === 'reparentFrame'
      if (!adding) await team.boss.edit(id, [root, detail])
      const [parent, child] = (await inspect(editor(), id)).ids
      if (!adding && (parent === undefined || child === undefined)) throw Error('Missing initial identities')
      if (!adding && !linking) await team.boss.edit(id, [{ edit: 'reparentFrame', id: child, parent }])
      const before = await inspect(other(), id)
      record(name + ' initial', adding ? [] : [initial, linking ? free : attached], before.rows)
      const subject = (edit: Edit, bad: Edit, failure: string, after: readonly unknown[]) => ({
        edit,
        bad,
        failure,
        after,
      })
      const { edit, bad, failure, after } =
        name === 'addFrame'
          ? subject(root, { ...root, width: 0 }, 'invalid', [initial])
          : name === 'renameFrame'
            ? subject(
                { edit: name, id: child, label: 'R&D 東京' },
                { edit: name, id: 'b_absent', label: 'Missing' },
                'deleted',
                [initial, ['R&D 東京', ...attached.slice(1)]],
              )
            : name === 'moveFrame'
              ? subject(
                  { edit: name, id: parent, x: 10, y: -10 },
                  { edit: name, id: parent, x: 1e16, y: 0 },
                  'invalid',
                  [
                    ['Root', null, 10, -10, 10, -10, 10, -10, 210, 90],
                    ['Detail', 'Root', 160, 50, 150, 60, 160, 50, 210, 90],
                  ],
                )
              : subject(
                  { edit: 'reparentFrame', id: child, parent: linking ? parent : null },
                  { edit: 'reparentFrame', id: parent, parent: linking ? parent : child },
                  'invalid',
                  [initial, linking ? attached : free],
                )
      const { client } = editor()
      const ask = { id, what: 'capabilities', place: 'board.' + edit.edit } as const
      const info = good(await client.act('fetch', ask)).operations?.[0]
      const view = good(await reader().client.act('fetch', ask)).operations?.[0]
      record(
        name + ' discovery',
        [ask.place, 'allowed', true, 'denied'],
        [info?.id, info?.permission, info?.schema !== undefined, view?.permission],
      )
      refused(name + ' tenant', 'not_found', await outside().client.act('fetch', ask))
      refused(name + ' viewer', 'not_allowed', await reader().client.act('edit', await proposal(reader(), id, edit)))
      refused(name + ' invalid', failure, await client.act('edit', await proposal(editor(), id, bad)))
      expect(await inspect(editor(), id)).toEqual(before)
      const stale = await proposal(other(), id, edit)
      const request = good(client.prepare('edit', await proposal(editor(), id, edit)))
      const applied = good(await request.send()),
        retry = good(await request.send()),
        change = idIn(applied, 'change')
      const revision = before.revision + 1
      record(name + ' retry', [revision, revision, true], [applied.revision, retry.revision, change === retry.change])
      refused(name + ' concurrent', 'changed_since', await other().client.act('edit', stale))
      const saved = await inspect(reader(), id)
      record(name + ' persisted', [revision, after], [saved.revision, saved.rows])
      if (!adding) expect(saved.ids).toEqual(before.ids)
      verify.push(async () => {
        const reopened = await inspect(other(), id)
        expect(reopened.ids).toEqual(saved.ids)
        record(name + ' restart', [revision, after], [reopened.revision, reopened.rows])
        const back = editor()
        const undo = good(await back.client.act('undo', { of: [change], changeId: back.who.changeId() }))
        const restored = await inspect(reader(), id)
        expect(restored.ids).toEqual(before.ids)
        record(name + ' undo', ['done', revision + 1, before.rows], [undo.status, restored.revision, restored.rows])
      })
    }
    await office.close()
    office = start()
    await office.listen({ port })
    for (const check of verify) await check()
    process.stdout.write('BO02_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}

it('T13 A02 reopens independent Board frame changes through an installed typed client [cap:BO-02] [cap:CMD-BOARD-ADD-FRAME] [cap:CMD-BOARD-RENAME-FRAME] [cap:CMD-BOARD-MOVE-FRAME] [cap:CMD-BOARD-REPARENT-FRAME]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(50)
  })
}, 120_000)

it('T16 A02 reopens independent Board frame changes over HTTP and MCP [cap:BO-02] [cap:CMD-BOARD-ADD-FRAME] [cap:CMD-BOARD-RENAME-FRAME] [cap:CMD-BOARD-MOVE-FRAME] [cap:CMD-BOARD-REPARENT-FRAME]', async () => {
  const http = await compare(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await compare(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120_000)
