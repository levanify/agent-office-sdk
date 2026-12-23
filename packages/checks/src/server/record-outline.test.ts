import { actionClient, type OfficeActionClient } from '@office/core'
import { tables, type TableEdit } from '@office/table'
import { contactTables } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

const schema = {
  edit: 'createTable',
  label: 'Projects',
  fields: [
    { id: 'f_1', kind: 'text', label: 'Name', required: true },
    { id: 'f_2', kind: 'date', label: 'Start', required: false },
    { id: 'f_3', kind: 'date', label: 'Finish', required: false },
  ],
}
type Connect = (caller: Caller) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Connect) {
  const place = await makePlace()
  const firstServer = openOffice(place)
  const { port } = await firstServer.listen({ port: 0 })
  await firstServer.close()
  const origin = 'http://127.0.0.1:' + port
  const office = openOffice(place, { origin, types: [contactTables({ scalarFields: true, recordOutlines: true })] })
  try {
    await office.listen({ port })
    const connect = via(origin)
    const own = await company(office, 'acme')
    const boss = own.boss
    const id = idIn(await boss.do('create', { type: 'records', title: 'Roster', in: own.shared }))
    await boss.edit(id, [schema])
    const agent = await agentOf(await joins(office, own, 'reader', 'viewer'))
    const client = connect(agent)
    const writer = connect(await agentOf(boss))
    const remote = connect(await agentOf((await company(office, 'others')).boss))
    const header = good(await client.act('fetch', { id, what: 'object' }))
    const table = idIn(header.objects?.[0] ?? {})
    const add = (name: string, start: string | null, end: string | null) => ({
      edit: 'addRecord',
      table,
      values: [
        { field: 'f_1', display: name },
        { field: 'f_2', display: start },
        { field: 'f_3', display: end },
      ],
    })
    await boss.edit(id, [
      add('A', '2024-02-28', '2024-03-01'),
      add('B', '2024-02-29', '2024-03-01'),
      add('C', '2024-03-02', '2024-03-02'),
      add('D', null, null),
    ])
    const observations: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual).toEqual(expected)
      observations.push({ surface, operation, expected, actual })
    }
    const refusal = (operation: string, expected: string, answer: unknown) =>
      record(operation, expected, z.object({ refused: z.string() }).parse(answer).refused)
    const read = { id, what: 'object', place: table } as const
    const prior = good(await client.act('fetch', read))

    const grid = { columns: ['f_1'], frozen: 0, outline: true as const }
    const request = { ...read, recordGrid: grid }
    const get = (name: string) => idIn(prior.objects?.find((row) => row.record?.cells[0]?.value === name) ?? {})
    const a = get('A'),
      b = get('B'),
      c = get('C'),
      d = get('D')
    const move = (record: string, parent: string | null, position = 0) =>
      ({ edit: 'moveRecord', record, parent, table, position }) satisfies TableEdit
    const fold = (record: string, collapsed = true) =>
      ({ edit: 'collapseRecord', record, table, collapsed }) satisfies TableEdit
    const snapshot = async () => good(await client.act('fetch', request))
    const readNames = async () => (await snapshot()).objects?.map((row) => row.record?.cells[0]?.display)
    const flat = async () => good(await client.act('fetch', read)).objects
    const visible = async () =>
      (await snapshot()).objects?.map((row) => [
        row.record?.cells[0]?.display,
        row.record?.outline?.depth,
        row.record?.outline?.collapsed,
        row.record?.outline?.children,
        row.record?.cells.length,
      ])
    const prepare = async (who: OfficeActionClient, edit: TableEdit) => {
      const fresh = good(await who.act('fetch', read))
      return good(
        who.prepare('edit', {
          id,
          edits: [edit],
          baseRevision: fresh.revision,
          exactRevision: true,
          seen: [fresh.seen],
          request: fresh.request,
          changeId: boss.changeId(),
        }),
      )
    }
    const twice = async (edit: TableEdit, revision: number) => {
      const plan = await prepare(writer, edit)
      const first = good(await plan.send()),
        again = good(await plan.send())
      record(
        edit.edit + ' retry',
        [revision, revision, true],
        [first.revision, again.revision, idIn(first, 'change') === idIn(again, 'change')],
      )
      return idIn(first, 'change')
    }
    const reverse = async (change: string) =>
      idIn(good(await writer.act('undo', { of: [change], changeId: boss.changeId() })), 'change')

    for (const cmd of [move(c, a), fold(a)]) {
      const place = 'records.' + cmd.edit
      const op = good(await writer.act('fetch', { id, what: 'capabilities', place })).operations?.[0]
      record(
        cmd.edit + ' discovery',
        [place, 'allowed', true],
        [
          op?.id,
          op?.permission,
          JSON.stringify(op?.schema ?? {}).includes(cmd.edit === 'moveRecord' ? 'parent' : 'collapsed'),
        ],
      )
      refusal(cmd.edit + ' viewer', 'not_allowed', await (await prepare(client, cmd)).send())
      refusal(cmd.edit + ' missing', 'deleted', await (await prepare(writer, { ...cmd, record: 'r_gone' })).send())
    }
    refusal('other organization', 'not_found', await remote.act('fetch', request))
    refusal(
      'mixed sort',
      'invalid',
      await client.act('fetch', { ...request, recordOrder: [{ field: 'f_1', direction: 'asc' }] }),
    )
    refusal('missing parent', 'deleted', await (await prepare(writer, move(a, 'r_gone'))).send())
    refusal('bad position', 'invalid', await (await prepare(writer, move(a, b, 8))).send())
    const pending = await prepare(writer, fold(a))
    const first = await twice(move(c, a), 3)
    refusal('stale collapse', 'changed_since', await pending.send())
    const undone = await reverse(first)
    record(
      'undo move',
      true,
      JSON.stringify(await readNames()) === JSON.stringify(prior.objects?.map((row) => row.record?.cells[0]?.display)),
    )
    await reverse(undone)
    record('redo move', true, (await snapshot()).objects?.find((row) => row.id === c)?.record?.outline?.parent === a)
    good(await (await prepare(writer, move(d, a))).send())
    const waiting = await prepare(writer, move(a, b))
    const collapse = await twice(fold(a), 7)
    refusal('stale move', 'changed_since', await waiting.send())
    const expanded = await reverse(collapse)
    record('undo collapse', 4, (await readNames())?.length)
    await reverse(expanded)
    record('redo collapse', 2, (await readNames())?.length)
    good(await (await prepare(writer, move(a, b))).send())
    const nested = [
      ['B', 0, false, 1, 1],
      ['A', 1, true, 2, 1],
    ]
    record('collapsed subtree', nested, await visible())
    refusal('cycle', 'invalid', await (await prepare(writer, move(b, c))).send())
    refusal('self', 'invalid', await (await prepare(writer, move(b, b))).send())
    refusal(
      'nonempty parent',
      'invalid',
      await (await prepare(writer, { edit: 'deleteRecord', table, record: a })).send(),
    )
    record('unchanged after refusal', nested, await visible())
    record('flat projection preserved', true, JSON.stringify(await flat()) === JSON.stringify(prior.objects))
    const page = good(await client.act('fetch', { ...request, limit: 1 }))
    const after = idIn(page, 'next')
    const next = good(await client.act('fetch', { ...request, limit: 1, after }))
    record(
      'continuation',
      [true, true, 1],
      [page.objects?.[0]?.id === b, next.objects?.[0]?.id === a, next.objects?.[0]?.record?.outline?.depth],
    )
    refusal('other view', 'changed_since', await client.act('fetch', { ...read, limit: 1, after }))
    refusal('other caller', 'changed_since', await writer.act('fetch', { ...request, limit: 1, after }))
    const download = good(await client.act('download', { id, format: 'records' }))
    const bytes = new Uint8Array(await (await fetch(idIn(download, 'url'))).arrayBuffer())
    const session = good(
      tables.open(bytes, {
        context: () => {
          throw Error('Read only')
        },
      }),
    )

    const reopened = good(session.outline(table))
    record(
      'restored outline',
      [true, true, true],
      [reopened[0]?.id === b, reopened[1]?.id === a, reopened[1]?.collapsed],
    )
    record(
      'opt-in import',
      true,
      'snapshot' in contactTables({ scalarFields: true, recordOutlines: true }).readOffice(bytes, 'Plan.records'),
    )
    refusal('disabled import', 'invalid', contactTables({ scalarFields: true }).readOffice(bytes, 'Plan.records'))
    good(await (await prepare(writer, fold(a, false))).send())
    refusal('stale page', 'changed_since', await client.act('fetch', { ...request, limit: 1, after }))
    record('preserved child order', ['B', 'A', 'D', 'C'], await readNames())
    record(
      'stable sibling positions',
      [0, 0, 0, 1],
      (await snapshot()).objects?.map((row) => row.record?.outline?.position),
    )
    good(await (await prepare(writer, move(d, null, 0))).send())
    record('move to root', ['D', 'B', 'A', 'C'], await readNames())
    record('final flat order', true, JSON.stringify(await flat()) === JSON.stringify(prior.objects))
    process.stdout.write('OUTLINE_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((item) => item.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('T13 moves and restores a collapsed subtree using the installed SDK [cap:RT-14] [cap:RT-23] [cap:CMD-RECORDS-MOVE-RECORD] [cap:CMD-RECORDS-COLLAPSE-RECORD]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toContainEqual(['D', 'B', 'A', 'C'])
  })
}, 120_000)
it('T16 compares nested and flat tables after edits on HTTP and MCP [cap:RT-14] [cap:RT-23] [cap:CMD-RECORDS-MOVE-RECORD] [cap:CMD-RECORDS-COLLAPSE-RECORD]', async () => {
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
