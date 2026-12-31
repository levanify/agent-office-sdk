import { Schema } from 'effect'
import {
  actionClient,
  filterScreen,
  filterView,
  isRefusal,
  type OfficeActionClient,
  type FilterView,
} from '@office/core'
import { expect, it } from 'vitest'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { askMcp, overMcp } from './over-mcp.ts'
import { agentOf, company, good, joins, type Caller } from './test-office.ts'

type Connect = (agent: Caller, origin: string) => OfficeActionClient
const action = 'spreadsheet.filterView'
const place = 'Sheet1!A1:C5'
const east: FilterView = {
  name: 'Mine',
  columns: [
    { column: 'Team', values: ['East', 'Both'] },
    { column: 'Amount', conditions: [{ is: 'greaterThan', value: 0 }] },
  ],
}
const west: FilterView = { name: 'Mine', columns: [{ column: 'Team', values: ['West', 'Both'] }] }
async function compare(surface: 'sdk' | 'http' | 'mcp', connect: Connect) {
  const files = await openFiles()
  try {
    const { boss, mia, origin, office, acme } = files
    const me = await agentOf(mia),
      peer = await agentOf(boss),
      client = connect(me, origin),
      other = connect(peer, origin)
    const id = await sheetWith(
      boss,
      'Accounts',
      [
        ['Team', 'Amount', 'Units'],
        ['East', 2, 1],
        ['Both', 4, 3],
        ['West', 8, 9],
        ['East', 0, 3],
      ],
      acme.shared,
    )
    await boss.edit(id, [{ edit: 'setTable', range: place, name: 'Orders' }])
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    function record(operation: string, expected: unknown, actual: unknown) {
      expect(actual, operation).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const refuse = (operation: string, expected: string, result: unknown) =>
      record(operation, expected, isRefusal(result) ? result.refused : 'accepted')
    const outline = good(await client.act('fetch', { id, what: 'outline' }))
    record('discover private sheet filters', true, outline.notes?.some((note) => note.includes(action)) ?? false)
    const inspect = (who = me) =>
      connect(who, origin).act('session', { id, changeId: who.changeId(), command: { action, step: 'inspect' } })
    const first = good(await inspect())
    const mine = { action, session: first.session, revision: 2 } as const
    const initial = Schema.decodeUnknownSync(filterScreen)(first.screen)
    record(
      'no personal criteria until saved',
      [1, 2, [], false, false],
      [first.sequence, initial.revision, initial.views, initial.canUndo, initial.canRedo],
    )
    const save = { ...mine, sequence: 1, step: 'save', place: 'Orders', view: east } as const
    const input = { id, changeId: me.changeId(), command: save }
    const expected = [{ place, view: east }]
    const saved = good(await client.act('session', input))
    record('save private predicates', expected, Schema.decodeUnknownSync(filterScreen)(saved.screen).views)
    const retry = good(await client.act('session', input))
    record('retry without double write', [2, true], [retry.sequence, retry.session === first.session])
    const second = good(await inspect(peer))
    record('another editor has no private criteria', [], Schema.decodeUnknownSync(filterScreen)(second.screen).views)
    refuse(
      'another actor cannot use my session',
      'not_allowed',
      await other.act('session', { ...input, changeId: peer.changeId() }),
    )
    const savedWest = good(
      await other.act('session', {
        ...input,
        changeId: peer.changeId(),
        command: { ...save, session: second.session, view: west },
      }),
    )
    record(
      'save the same name independently',
      [{ place, view: west }],
      Schema.decodeUnknownSync(filterScreen)(savedWest.screen).views,
    )
    const visible = async (who: OfficeActionClient, screen: unknown) => {
      const [item] = Schema.decodeUnknownSync(filterScreen)(screen).views
      if (item?.place === undefined) throw Error('Missing saved range')
      return good(
        await who.act('fetch', {
          id,
          what: 'object',
          place: item.place,
          filterView: Schema.decodeUnknownSync(filterView)(item.view),
        }),
      ).objects?.map((row) => row.place)
    }
    record(
      'simultaneous projections on the same table',
      [
        ['Sheet1!2:2', 'Sheet1!3:3'],
        ['Sheet1!3:3', 'Sheet1!4:4'],
      ],
      await Promise.all([visible(client, saved.screen), visible(other, savedWest.screen)]),
    )
    const remove = { ...mine, step: 'remove', sequence: 2, name: 'Mine' } as const
    const removeOnce = () => client.act('session', { id, command: remove, changeId: me.changeId() })
    const racing = await Promise.all([removeOnce(), removeOnce()])
    record(
      'race one private sequence',
      ['changed_since', 'ok'],
      racing.map((answer) => (isRefusal(answer) ? answer.refused : 'ok')).sort(),
    )
    refuse('retry after a later change is stale', 'changed_since', await client.act('session', input))
    record('removed only here', [], Schema.decodeUnknownSync(filterScreen)(good(await inspect()).screen).views)
    record(
      'other account intact',
      [{ place, view: west }],
      Schema.decodeUnknownSync(filterScreen)(good(await inspect(peer)).screen).views,
    )
    const back = async (step: 'undo' | 'redo', sequence: number) =>
      client.act('session', { id, changeId: me.changeId(), command: { ...mine, step, sequence } })
    const undo = Schema.decodeUnknownSync(filterScreen)(good(await back('undo', 3)).screen)
    record('undo private deletion', [true, expected], [undo.canRedo, undo.views])
    record(
      'redo private deletion',
      [],
      Schema.decodeUnknownSync(filterScreen)(good(await back('redo', 4)).screen).views,
    )
    refuse('no more redo', 'invalid', await back('redo', 5))
    good(await back('undo', 5))
    const replace = (view: FilterView) =>
      client.act('session', { id, changeId: me.changeId(), command: { ...save, view, sequence: 6, replace: true } })
    refuse(
      'invalid column',
      'invalid',
      await replace({ name: 'Mine', columns: [{ column: 'Missing', values: ['A'] }] }),
    )
    refuse(
      'bounded settings',
      'invalid',
      await replace({ name: 'Mine', columns: [{ column: 'Team', values: ['x'.repeat(17000)] }] }),
    )
    record('failure leaves sequence and views intact', 6, good(await inspect()).sequence)
    for (const role of ['commenter', 'viewer'])
      refuse(
        role + ' cannot load account filters',
        'not_allowed',
        await inspect(await agentOf(await joins(office, acme, role, role))),
      )
    const reader = await agentOf(mia, true)
    const operation = 'read-only connection cannot open a private session'
    if (surface === 'mcp') {
      const list = Schema.Struct({
        result: Schema.Struct({ tools: Schema.Array(Schema.Struct({ name: Schema.String })) }),
      })
      const permitted = Schema.decodeUnknownSync(list)((await askMcp(origin, reader.key, 'tools/list')).json)
      expect(permitted.result.tools.map((t) => t.name)).toEqual(['search', 'fetch', 'download', 'open'])
      const result = await askMcp(origin, reader.key, 'tools/call', {
        name: 'session',
        arguments: { id, changeId: reader.changeId(), command: { action, step: 'inspect' } },
      })
      const denied = Schema.decodeUnknownSync(
        Schema.Struct({ error: Schema.Struct({ code: Schema.Int, message: Schema.String }) }),
      )(result.json)
      expect(denied.error.message).toContain('There is no tool called session')
      expect(denied.error.code).toBe(-32602)
      record(operation, true, denied.error.code === -32602)
    } else {
      const result = await inspect(reader)
      expect(result).toMatchObject({ refused: 'not_allowed' })
      record(operation, true, isRefusal(result) && result.refused === 'not_allowed')
    }
    refuse('other organisation', 'not_found', await inspect(await agentOf((await company(office, 'other')).boss)))
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!B3', values: [[0]] }])
    refuse('stale workbook', 'changed_since', await replace(west))
    record(
      'current predicates recompute after an edit',
      ['Sheet1!2:2'],
      await visible(client, good(await inspect()).screen),
    )
    await boss.edit(id, [{ edit: 'protectSheet', sheet: 'Sheet1', on: true, allowed: [] }])
    const hidden = Schema.decodeUnknownSync(filterScreen)(good(await inspect()).screen)
    record('protected target unavailable', true, hidden.views[0]?.place === undefined)
    refuse(
      'refuse protected target',
      'not_allowed',
      await client.act('session', {
        id,
        changeId: me.changeId(),
        command: { ...save, sequence: 6, revision: 4, replace: true },
      }),
    )
    const removed = good(
      await client.act('session', { id, changeId: me.changeId(), command: { ...remove, sequence: 6, revision: 4 } }),
    )
    record('can forget unavailable target', [], Schema.decodeUnknownSync(filterScreen)(removed.screen).views)
    process.stdout.write('PRIVATE_VIEWS_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((row) => row.actual)
  } finally {
    await files.close()
  }
}
it('S13 saves, reads, retries and removes account filters with the installed SDK [cap:SH-22]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', (agent) => connect(agent))).toHaveLength(27)
  })
}, 120_000)
it('S13 checks actor isolation, exact revision, mask restoration and permissions over HTTP and MCP [cap:SH-22]', async () => {
  const http = await compare('http', (who, origin) =>
    actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await compare('mcp', (who, origin) => actionClient((name, body) => overMcp(who, origin).send(name, body)))
  expect(http).toEqual(mcp)
}, 120_000)
