import { actionClient, type OfficeActionClient } from '@office/core'
import { tables } from '@office/table'
import { contactTables, Contract } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

const schema = {
  edit: 'createTable',
  label: 'Times',
  fields: [
    { id: 'f_1', kind: 'text', label: 'Region', required: true },
    { id: 'f_2', kind: 'flag', label: 'Paid', required: false },
    { id: 'f_3', kind: 'duration', label: 'Elapsed', required: false },
  ],
}
type Connect = (caller: Caller) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Connect) {
  const place = await makePlace()
  const firstServer = openOffice(place)
  const { port } = await firstServer.listen({ port: 0 })
  await firstServer.close()
  const origin = 'http://127.0.0.1:' + port
  const office = openOffice(place, { origin, types: [contactTables({ scalarFields: true })] })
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
    const add = (region: string, flag: string | null, elapsed: string | null) => ({
      edit: 'addRecord',
      table,
      values: [
        { field: 'f_1', display: region },
        { field: 'f_2', display: flag },
        { field: 'f_3', display: elapsed },
      ],
    })
    await boss.edit(id, [
      add('East', null, '25:10:00'),
      add('West', null, '24:01:03'),
      add('East', 'false', '1:00:00'),
      add('East', null, '0:48:57'),
      add('West', 'true', null),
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
    const group = { dimensions: ['f_2', 'f_1'], duration: 'f_3', unit: 'days' as const }
    const grid = {
      columns: ['f_1', 'f_2', 'f_3'],
      frozen: 0,
      dashboard: { widgets: ['bars', 'metric'] as const, limit: 1 },
    }
    const request = {
      recordGrid: grid,
      ...read,
      recordGroup: group,
      recordOrder: [
        { field: 'f_1', direction: 'asc' as const },
        { field: 'f_3', direction: 'desc' as const },
      ],
      limit: 1,
    }
    const first = good(await client.act('fetch', request))
    const after = idIn(first, 'next')
    const all = first.recordDashboard?.widgets
    record(
      'single revision',
      [2, 1, ['bars', 'metric']],
      [first.revision, first.objects?.length, all?.map((widget) => widget.kind)],
    )
    const total = { kind: 'metric', count: 5, seconds: 183600, elapsed: '2d 03:00:00' }
    const root = { field: 'f_2', key: null }
    const east = { field: 'f_1', key: 'East' }
    record(
      'first bar window',
      {
        kind: 'bars',
        offset: 0,
        total: 4,
        items: [{ path: [root, east], count: 2, seconds: 93537, elapsed: '1d 01:58:57' }],
      },
      all?.[0],
    )
    record('whole metric', total, all?.[1])
    const second = good(await client.act('fetch', { ...request, after }))
    record(
      'next contributor same dashboard',
      [true, true],
      [
        second.objects?.[0]?.id !== first.objects?.[0]?.id,
        JSON.stringify(second.recordDashboard) === JSON.stringify(first.recordDashboard),
      ],
    )
    const offset = { ...grid, dashboard: { ...grid.dashboard, offset: 1, limit: 3 } }
    const other = good(await client.act('fetch', { ...request, recordGrid: offset }))
    const bars = other.recordDashboard?.widgets[0]
    record(
      'remaining bars',
      [
        [86463, 1],
        [3600, 1],
        [0, 1],
      ],
      bars?.kind === 'bars' ? bars.items.map((bar) => [bar.seconds, bar.count]) : [],
    )
    record('independent windows', total, other.recordDashboard?.widgets[1])
    refusal(
      'different chart window',
      'changed_since',
      await client.act('fetch', { ...request, recordGrid: offset, after }),
    )
    refusal('foreign tenant', 'not_found', await remote.act('fetch', request))
    const filter = { mode: 'all' as const, clauses: [{ field: 'f_1', equals: 'East' }] }
    const selected = good(
      await client.act('fetch', {
        ...request,
        recordFilter: filter,
        recordGrid: { ...grid, dashboard: { widgets: ['metric', 'bars'] } },
      }),
    )
    const selectedBars = selected.recordDashboard?.widgets[1]
    record(
      'filtered metric',
      { kind: 'metric', count: 3, seconds: 97137, elapsed: '1d 02:58:57' },
      selected.recordDashboard?.widgets[0],
    )
    record(
      'filtered chart',
      [93537, 3600],
      selectedBars?.kind === 'bars' ? selectedBars.items.map((bar) => bar.seconds) : [],
    )
    const contributors = good(
      await client.act('fetch', {
        ...request,
        recordFilter: { ...filter, clauses: [...filter.clauses, { field: 'f_2', equals: null }] },
        limit: 5,
      }),
    )
    record(
      'contributing records',
      [2, true, true],
      [
        contributors.objects?.length,
        contributors.objects?.[0]?.id === first.objects?.[0]?.id,
        contributors.objects?.[1]?.id === second.objects?.[0]?.id,
      ],
    )
    const empty = good(
      await client.act('fetch', {
        ...request,
        recordFilter: { mode: 'all', clauses: [{ field: 'f_1', equals: 'Absent' }] },
      }),
    )
    record(
      'empty view',
      [
        { kind: 'bars', total: 0, offset: 0, items: [] },
        { kind: 'metric', count: 0, seconds: 0, elapsed: '0d 00:00:00' },
      ],
      empty.recordDashboard?.widgets,
    )
    const counts = good(
      await client.act('fetch', {
        ...request,
        recordGroup: { dimensions: ['f_2'] },
        recordGrid: { ...grid, dashboard: { widgets: ['metric'] } },
      }),
    )
    record('count only', [{ kind: 'metric', count: 5 }], counts.recordDashboard?.widgets)
    for (const [label, dashboard] of [
      ['repeat', ['bars', 'bars']],
      ['empty', []],
    ] as const)
      refusal(
        label,
        'invalid',
        await client.act('fetch', { ...request, recordGrid: { ...grid, dashboard: { widgets: dashboard } } }),
      )
    for (const [label, change] of [
      ['metric with window', { widgets: ['metric'], offset: 1 }],
      ['past end', { widgets: ['bars'], offset: 4 }],
      ['oversize', { widgets: ['bars'], limit: 501 }],
    ] as const)
      refusal(label, 'invalid', await client.act('fetch', { ...request, recordGrid: { ...grid, dashboard: change } }))
    refusal('missing dimensions', 'invalid', await client.act('fetch', { ...read, recordGrid: grid }))
    refusal(
      'hidden measure',
      'invalid',
      await client.act('fetch', { ...request, recordGrid: { ...grid, columns: ['f_1', 'f_2'] } }),
    )
    const untouched = good(await client.act('fetch', read))
    record(
      'private query',
      [true, true],
      [untouched.recordDashboard === undefined, JSON.stringify(untouched.objects) === JSON.stringify(prior.objects)],
    )
    const edit = { edit: 'setField', table, record: idIn(first.objects?.[0] ?? {}), field: 'f_3', display: '27:10:00' }
    refusal(
      'viewer edit',
      'not_allowed',
      await client.act('edit', {
        id,
        request: first.request,
        seen: [first.seen],
        baseRevision: first.revision,
        edits: [edit],
        changeId: agent.changeId(),
      }),
    )
    const seen = good(await writer.act('fetch', { id, what: 'outline' }))
    const update = good(
      writer.prepare('edit', {
        id,
        request: seen.request,
        seen: [seen.seen],
        baseRevision: seen.revision,
        edits: [edit],
        changeId: boss.changeId(),
      }),
    )
    const applied = good(await update.send()),
      again = good(await update.send())
    record('retry', [3, 3, true], [applied.revision, again.revision, idIn(applied, 'change') === idIn(again, 'change')])
    refusal('stale rows', 'changed_since', await client.act('fetch', { ...request, after }))
    const current = good(await client.act('fetch', request))
    const revised = current.recordDashboard?.widgets[0]
    record(
      'both refreshed',
      [3, 100737, 190800],
      [
        current.revision,
        revised?.kind === 'bars' ? revised.items[0]?.seconds : null,
        current.recordDashboard?.widgets[1]?.seconds,
      ],
    )
    const download = good(await client.act('download', { id, format: 'records' }))
    const bytes = new Uint8Array(await (await fetch(idIn(download, 'url'))).arrayBuffer())
    const session = good(
      tables.open(bytes, {
        context: () => {
          throw Error('Read only')
        },
      }),
    )
    const grouped = good(session.group(table, {}, group.dimensions, group.duration))
    record(
      'reopened total',
      190800,
      grouped.reduce((total, group) => total + group.seconds, 0),
    )
    const undo = good(await writer.act('undo', { of: [idIn(applied, 'change')], changeId: boss.changeId() }))
    const restored = good(await client.act('fetch', request))
    record(
      'undo',
      ['done', 4, true],
      [
        undo.status,
        restored.revision,
        JSON.stringify(restored.recordDashboard) === JSON.stringify(first.recordDashboard),
      ],
    )
    const unpaid = idIn(prior.objects?.find((row) => row.record?.cells[1]?.value === false) ?? {})
    await boss.edit(id, [{ ...edit, record: unpaid, display: '2501999792983:00:00' }])
    const separate = good(await client.act('fetch', { ...read, recordGroup: group }))
    record(
      'safe separate groups',
      true,
      separate.objects?.every((row) => Number.isSafeInteger(row.record?.groups?.[0]?.seconds)),
    )
    refusal('unsafe sum', 'invalid', await client.act('fetch', request))
    process.stdout.write('DASHBOARD_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((item) => item.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('T13 filters dashboard measures and checks contributors using the installed SDK [cap:RT-35] [cap:RT-36] [cap:RT-37]', async () => {
  const contract = new Contract()
  for (const installed of [false, true]) {
    const fields = z
      .object({ properties: z.record(z.string(), z.unknown()) })
      .parse(contract.inputOf('fetch', new Set(installed ? ['records'] : []))).properties
    expect(JSON.stringify(fields['recordGrid'] ?? {}).includes('dashboard')).toBe(installed)
  }
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toContainEqual(['done', 4, true])
  })
}, 120_000)
it('T16 compares synchronized bars and metrics on HTTP and MCP [cap:RT-35] [cap:RT-36] [cap:RT-37]', async () => {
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
