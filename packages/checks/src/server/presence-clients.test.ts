import { readAs, actionClient, actions, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { Result, Schema } from 'effect'
import { Browser } from './browser.ts'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { goesLive } from './live-person.ts'
import { overHttp } from './over-http.ts'
import { asListed, askMcp, overMcp } from './over-mcp.ts'
import { agentOf, good, idIn, joins, numberIn, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
async function exercise(surface: 'sdk' | 'http' | 'mcp', access: (origin: string) => Connect) {
  const files = await openFiles()
  try {
    const { boss, mia, office, acme, origin } = files
    const id = await sheetWith(boss, 'Research', [[1, 2, 3]], acme.shared)
    const reader = await joins(office, acme, 'audience', 'viewer')
    const actor = await agentOf(mia),
      connect = access(origin),
      writer = connect(actor)
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    const check = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual, surface + ' ' + operation).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const join = {
      id,
      changeId: actor.changeId(),
      command: { action: 'join', selection: 'Sheet1!B1', baseRevision: 1 },
    } as const
    const result = good(await writer.act('session', join))
    const { session } = result
    check(
      'publish',
      [1, 'Sheet1!B1', 1, 'selecting'],
      [result.sequence, result.selection, result.revision, result.status],
    )
    check('repeat join', true, good(await writer.act('session', join)).session === session)
    const viewer = await connect(await agentOf(reader)).act('session', { ...join, changeId: reader.changeId() })
    check('viewer', 'not_allowed', isRefusal(viewer) ? viewer.refused : viewer.status)
    const observe = () => ({ id, changeId: actor.changeId(), command: { action: 'observe', session } }) as const
    const foreign = await connect(await agentOf(mia)).act('session', observe())
    check('other connection', 'not_allowed', isRefusal(foreign) ? foreign.refused : foreign.status)
    const added = await boss.edit(id, [{ edit: 'insertColumns', before: 'Sheet1!A', count: 1 }])
    const moved = good(await writer.act('session', observe()))
    check('follow column', [1, 'Sheet1!C1', 2], [moved.sequence, moved.selection, moved.revision])
    const sent = {
      id,
      changeId: actor.changeId(),
      command: { action: 'select', session, sequence: 1, baseRevision: 2, selection: 'Sheet1!B1:D1' },
    } as const
    const selected = good(await writer.act('session', sent))
    check('move', [2, 'Sheet1!B1:D1', 2], [selected.sequence, selected.selection, selected.revision])
    check('repeat move', 2, good(await writer.act('session', sent)).sequence)
    const stale = await writer.act('session', { ...sent, changeId: actor.changeId() })
    check('stale move', 'changed_since', isRefusal(stale) ? stale.refused : stale.status)
    const undo = good(await boss.send('undo', { of: [idIn(added, 'change')], changeId: boss.changeId() }))
    const followed = good(await writer.act('session', observe()))
    check(
      'undo insertion',
      ['done', 2, 'Sheet1!A1:C1', 3],
      [undo['status'], followed.sequence, followed.selection, followed.revision],
    )
    const exit = { id, changeId: actor.changeId(), command: { action: 'leave', session, sequence: 2 } } as const
    check('leave', 'left', good(await writer.act('session', exit)).status)
    check('repeat leave', 3, good(await writer.act('session', exit)).sequence)
    const gone = await writer.act('session', observe())
    check('observe after leaving', 'not_allowed', isRefusal(gone) ? gone.refused : gone.status)
    process.stdout.write('SHEET_PRESENCE_RESULTS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('E01 T12 tracks a spreadsheet selection and retries moves from the installed SDK [cap:SH-63] [cap:ACTION-SESSION]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(12)
}, 120000)
it('E01 T12 tracks the same spreadsheet selections and retries over HTTP and MCP [cap:SH-63] [cap:ACTION-SESSION]', async () => {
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
it('E01 T12 publishes the same session commands to writing clients and keeps required presentation fields [cap:SH-63] [cap:ACTION-SESSION]', async () => {
  const files = await openFiles()
  try {
    const { origin, mia } = files
    const listed = async (reads: boolean) => {
      const who = await agentOf(mia, reads)
      const listing = Schema.Struct({
        result: Schema.Struct({
          tools: Schema.Array(Schema.Struct({ name: Schema.String, inputSchema: Schema.Unknown })),
        }),
      })
      return Schema.decodeUnknownSync(listing)((await askMcp(origin, who.key, 'tools/list')).json).result.tools.find(
        (t) => t.name === 'session',
      )
    }
    const published = Schema.decodeUnknownSync(
      Schema.Struct({ actions: Schema.Struct({ session: Schema.Struct({ input: Schema.Unknown }) }) }),
    )((await new Browser(origin).get('/v1/description')).json)
    const schema = published.actions.session.input
    expect((await listed(false))?.inputSchema).toEqual(asListed(schema))
    for (const action of ['join', 'select', 'observe', 'leave', 'inspect', 'report', 'start', 'close', 'send'])
      expect(JSON.stringify(schema)).toContain(JSON.stringify(action))
    expect(await listed(true)).toBeUndefined()
    const id = await sheetWith(files.boss, 'Team', [[1]], files.acme.shared)
    const result = await mia.do('session', { id, command: { action: 'join', selection: 'Sheet1!A1', baseRevision: 1 } })
    const { people, selection, revision, ...reply } = result
    expect(people).toEqual([])
    expect([selection, revision]).toEqual(['Sheet1!A1', 1])
    const screen = { slide: 'Slide 1', black: false }
    const valid = (fields: object) => Result.isSuccess(readAs(actions.session.reply, { ...reply, ...fields }))
    for (const status of ['active', 'closed', 'rejected']) {
      expect(valid({ status })).toBe(false)
      expect(valid({ status, screen })).toBe(true)
    }
    expect(valid({ status: 'waiting', screen })).toBe(false)
    expect(valid({ status: 'waiting', screen, pending: { action: 'next' } })).toBe(true)
    expect(valid({ status: 'selecting', revision, people, screen })).toBe(false)
    expect(valid({ status: 'left', revision, selection })).toBe(false)
  } finally {
    await files.close()
  }
}, 120000)
it('E01 T12 measures 100 agent moves during a typing hold and preserves that hold [cap:SH-63] [cap:ACTION-SESSION]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, office, acme } = files
    const id = await sheetWith(
      boss,
      'Model',
      Array.from({ length: 1000 }, (_, i) => [i, 2 * i]),
      acme.shared,
    )
    const live = goesLive(office, boss, id, 1)
    try {
      await live.next('welcome')
      const actor = await agentOf(mia)
      const session = idIn(
        await actor.do('session', { id, command: { action: 'join', selection: 'Sheet1!B1', baseRevision: 1 } }),
        'session',
      )
      const place = (await live.next('people')).people.find((p) => p.place !== undefined)?.place
      if (place === undefined) throw new Error('Missing live cell selection')
      live.say({ kind: 'hold', turn: 1000000001, place })
      await live.next('held')
      const samples: number[] = []
      for (let sequence = 1; sequence <= 100; sequence++) {
        const selection = 'Sheet1!B' + (sequence % 2 === 0 ? 1 : 1000)
        const start = performance.now()
        const reply = await actor.do('session', {
          id,
          command: { action: 'select', selection, session, sequence, baseRevision: 1 },
        })
        samples.push(performance.now() - start)
        expect(reply).toMatchObject({ sequence: sequence + 1, selection, revision: 1 })
      }
      expect(await actor.tryEdit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[100]] }])).toHaveProperty(
        'refused',
        'locked',
      )
      expect(numberIn(await boss.read(id, { what: 'outline' }))).toBe(1)
      expect(samples).toHaveLength(100)
      expect(samples.every((ms) => Number.isFinite(ms) && ms >= 0)).toBe(true)
      process.stdout.write('SHEET_PRESENCE_MS ' + JSON.stringify(samples) + '\n')
    } finally {
      live.leave()
    }
  } finally {
    await files.close()
  }
}, 120000)
