import { actionClient, type OfficeActionClient } from '@office/core'
import { contactTables, Contract } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

const schema = {
  edit: 'createTable',
  label: 'Queue',
  fields: [
    { id: 'f_1', kind: 'text', label: 'Region', required: true },
    { id: 'f_2', kind: 'flag', label: 'Paid', required: false },
    { id: 'f_3', kind: 'rating', label: 'Rank', maximum: 5, required: false },
  ],
}
type Connect = (caller: Caller) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Connect) {
  const place = await makePlace()
  const office = openOffice(place, { types: [contactTables({ scalarFields: true })] })
  try {
    const { port } = await office.listen({ port: 0 })
    const connect = via('http://127.0.0.1:' + port)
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
    const add = (region: string, flag: string | null, rank: string | null) => ({
      edit: 'addRecord',
      table,
      values: [
        { field: 'f_1', display: region },
        { field: 'f_2', display: flag },
        { field: 'f_3', display: rank },
      ],
    })
    await boss.edit(id, [
      add('East', 'false', '3'),
      add('East', 'true', null),
      add('West', 'false', null),
      add('North', null, '5'),
      add('South', 'false', '4'),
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
    const paid = { field: 'f_2', equals: false }
    const unset = { field: 'f_3', equals: null }
    const high = { field: 'f_3', equals: 4 }
    const clause = { mode: 'any' as const, clauses: [unset, high] }
    const all = { mode: 'all' as const, clauses: [paid, clause] }
    const request = {
      ...read,
      recordFilter: all,
      recordGrid: { columns: ['f_1'], frozen: 0 },
      recordOrder: [{ field: 'f_1', direction: 'asc' } as const],
      limit: 1,
    }
    const first = good(await client.act('fetch', request))
    const after = idIn(first, 'next')
    refusal('other tenant', 'not_found', await remote.act('fetch', request))
    refusal('other session cursor', 'changed_since', await writer.act('fetch', { ...request, after }))
    refusal(
      'different predicate',
      'changed_since',
      await client.act('fetch', { ...request, recordFilter: { ...all, mode: 'any' }, after }),
    )
    const second = good(await client.act('fetch', { ...request, after }))
    record(
      'nested pages',
      ['South', 'West', true],
      [first.objects?.[0]?.text, second.objects?.[0]?.text, second.next === undefined],
    )
    const any = good(
      await client.act('fetch', { ...request, limit: 10, recordFilter: { mode: 'any', clauses: [paid, unset] } }),
    )
    record(
      'Boolean alternatives',
      ['East', 'East', 'South', 'West'],
      any.objects?.map((item) => item.text),
    )
    const missing = good(
      await client.act('fetch', {
        ...request,
        recordFilter: { mode: 'all', clauses: [{ field: 'f_2', equals: null }] },
      }),
    )
    record(
      'null flag',
      ['North'],
      missing.objects?.map((item) => item.text),
    )
    const none = good(
      await client.act('fetch', {
        ...request,
        recordFilter: { mode: 'all', clauses: [paid, { ...paid, equals: true }] },
      }),
    )
    record('contradictory clauses', [], none.objects)
    for (const [name, condition] of [
      ['unknown field', { field: 'f_9', equals: null }],
      ['text flag', { field: 'f_2', equals: 'false' }],
      ['text rating', { field: 'f_3', equals: '4' }],
    ] as const)
      refusal(
        name,
        'invalid',
        await client.act('fetch', { ...read, recordFilter: { mode: 'all', clauses: [condition] } }),
      )
    refusal('no table', 'invalid', await client.act('fetch', { id, what: 'object', recordFilter: all }))
    const same = good(await client.act('fetch', read))
    record(
      'clearing restores all rows',
      [2, 5, true],
      [same.revision, same.objects?.length, JSON.stringify(prior.objects) === JSON.stringify(same.objects)],
    )
    const row = idIn(first.objects?.[0] ?? {})
    await boss.edit(id, [{ edit: 'setField', table, record: row, field: 'f_2', display: 'true' }])
    refusal('stale filter page', 'changed_since', await client.act('fetch', { ...request, after }))
    const updated = good(await client.act('fetch', request))
    record(
      'react to revision',
      [3, 'West', true],
      [updated.revision, updated.objects?.[0]?.text, updated.next === undefined],
    )
    process.stdout.write('FILTER_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((item) => item.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('T13 discovers private filters and reads typed predicates with the installed SDK [cap:RT-31]', async () => {
  const contract = new Contract()
  for (const installed of [false, true]) {
    const fields = z
      .object({ properties: z.record(z.string(), z.unknown()) })
      .parse(contract.inputOf('fetch', new Set(installed ? ['records'] : []))).properties
    expect(Object.hasOwn(fields, 'recordFilter')).toBe(installed)
  }
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toContainEqual([3, 'West', true])
  })
}, 120_000)
it('T16 compares nullable filtered pages and predicate refusals on HTTP and MCP [cap:RT-31]', async () => {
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
