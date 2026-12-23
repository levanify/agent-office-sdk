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
    const request = {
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
    refusal('other tenant', 'not_found', await remote.act('fetch', request))
    refusal('other session cursor', 'changed_since', await writer.act('fetch', { ...request, after }))
    refusal(
      'unit change',
      'changed_since',
      await client.act('fetch', { ...request, recordGroup: { ...group, unit: 'seconds' }, after }),
    )
    const rows = [...(first.objects ?? [])]
    let next = first.next
    while (next !== undefined && rows.length < 6) {
      const page = good(await client.act('fetch', { ...request, after: next }))
      rows.push(...(page.objects ?? []))
      next = page.next
    }
    record('disjoint members', [5, 5, true], [rows.length, new Set(rows.map((r) => r.id)).size, next === undefined])
    record(
      'path order',
      [
        [null, 'East'],
        [null, 'East'],
        [null, 'West'],
        [false, 'East'],
        [true, 'West'],
      ],
      rows.map((r) => r.record?.groups?.map((g) => g.key)),
    )
    record(
      'subtotals',
      [
        [180000, 93537],
        [180000, 93537],
        [180000, 86463],
        [3600, 3600],
        [0, 0],
      ],
      rows.map((r) => r.record?.groups?.map((g) => g.seconds)),
    )
    record(
      'root counts',
      [3, 3, 3, 1, 1],
      rows.map((r) => r.record?.groups?.[0]?.count),
    )
    record(
      'day remainder',
      ['2d 02:00:00', '1d 01:58:57'],
      rows[0]?.record?.groups?.map((g) => g.elapsed),
    )
    const east = good(
      await client.act('fetch', {
        ...request,
        recordFilter: { mode: 'all', clauses: [{ field: 'f_1', equals: 'East' }] },
        recordGroup: { ...group, unit: 'hours' },
      }),
    )
    record(
      'filtered total',
      ['25:58:57', '25:58:57'],
      east.objects?.[0]?.record?.groups?.map((g) => g.elapsed),
    )
    const counts = good(await client.act('fetch', { ...request, recordGroup: { dimensions: ['f_1'] } }))
    record('counts without time', [{ field: 'f_1', key: 'East', count: 3 }], counts.objects?.[0]?.record?.groups)
    refusal(
      'unknown dimension',
      'invalid',
      await client.act('fetch', { ...request, recordGroup: { dimensions: ['f_4'] } }),
    )
    refusal(
      'duplicate keys',
      'invalid',
      await client.act('fetch', { ...request, recordGroup: { dimensions: ['f_1', 'f_1'] } }),
    )
    refusal(
      'hidden dimension',
      'invalid',
      await client.act('fetch', { ...request, recordGrid: { columns: ['f_1', 'f_3'], frozen: 0 } }),
    )
    refusal(
      'wrong measure',
      'invalid',
      await client.act('fetch', { ...request, recordGroup: { ...group, duration: 'f_2' } }),
    )
    const change = { edit: 'setField', table, record: idIn(rows[0] ?? {}), field: 'f_3', display: '27:10:00' }
    async function update(display: string) {
      const seen = good(await writer.act('fetch', { id, what: 'outline' }))
      return good(
        writer.prepare('edit', {
          id,
          request: seen.request,
          seen: [seen.seen],
          baseRevision: seen.revision,
          changeId: boss.changeId(),
          edits: [{ ...change, display }],
        }),
      )
    }
    for (const bad of ['2:70:00', '-1:00:00', '9999999999999999:00:00'])
      refusal('invalid duration ' + bad, 'invalid', await (await update(bad)).send())
    const still = good(await client.act('fetch', read))
    record(
      'invalid writes unchanged',
      [2, true],
      [still.revision, JSON.stringify(still.objects) === JSON.stringify(prior.objects)],
    )
    const attempt = await update(change.display)
    const applied = good(await attempt.send()),
      retry = good(await attempt.send())
    record(
      'single write',
      [3, 3, true],
      [applied.revision, retry.revision, idIn(applied, 'change') === idIn(retry, 'change')],
    )
    refusal('stale total', 'changed_since', await client.act('fetch', { ...request, after }))
    const updated = good(await client.act('fetch', { ...request, recordGroup: { ...group, unit: 'seconds' } }))
    record(
      'updated seconds',
      ['187200 s', '100737 s'],
      updated.objects?.[0]?.record?.groups?.map((g) => g.elapsed),
    )
    const file = good(await client.act('download', { id, format: 'records' }))
    const bytes = new Uint8Array(await (await fetch(idIn(file, 'url'))).arrayBuffer())
    const session = good(
      tables.open(bytes, {
        context: () => {
          throw Error('Read only')
        },
      }),
    )
    const groups = good(session.group(table, {}, group.dimensions, group.duration))
    record(
      'reopened elapsed',
      [187200, 100737],
      [
        groups.find((g) => g.key === null)?.seconds,
        groups.find((g) => g.key === null)?.children.find((g) => g.key === 'East')?.seconds,
      ],
    )
    const undo = good(await writer.act('undo', { of: [idIn(applied, 'change')], changeId: boss.changeId() }))
    const final = good(await client.act('fetch', request))
    record('undo', ['done', 4, 180000], [undo.status, final.revision, final.objects?.[0]?.record?.groups?.[0]?.seconds])
    process.stdout.write('GROUP_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((item) => item.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('T13 reconciles grouped hours after a duration edit with the installed SDK [cap:RT-10] [cap:RT-33]', async () => {
  const contract = new Contract()
  for (const installed of [false, true]) {
    const fields = z
      .object({ properties: z.record(z.string(), z.unknown()) })
      .parse(contract.inputOf('fetch', new Set(installed ? ['records'] : []))).properties
    expect(Object.hasOwn(fields, 'recordGroup')).toBe(installed)
  }
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toContainEqual(['done', 4, 180000])
  })
}, 120_000)
it('T16 checks typed group keys and elapsed totals on HTTP and MCP [cap:RT-10] [cap:RT-33]', async () => {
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
