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
  label: 'Roster',
  fields: ['Region', 'Name', 'Note'].map((label, i) => ({
    id: 'f_' + String(i + 1),
    kind: 'text',
    label,
    required: false,
  })),
}
const grid = { columns: ['f_2', 'f_1'], frozen: 1 }
const order = [
  { field: 'f_1', direction: 'asc' },
  { field: 'f_2', direction: 'desc' },
] as const
type Connect = (caller: Caller) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Connect) {
  const place = await makePlace()
  const office = openOffice(place, { types: [contactTables()] })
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
    const add = (region: string | null, name: string) => ({
      edit: 'addRecord',
      table,
      values: [
        { field: 'f_1', display: region },
        { field: 'f_2', display: name },
        { field: 'f_3', display: 'Omit' },
      ],
    })
    await boss.edit(id, [
      add('West', 'Sam'),
      add('East', 'Sam'),
      add('East', 'Zed'),
      add('East', 'Sam'),
      add(null, 'Ada'),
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
    const request = { ...read, recordGrid: grid, recordOrder: [...order], limit: 2 }
    const first = good(await client.act('fetch', request))
    const after = idIn(first, 'next')
    refusal('other tenant', 'not_found', await remote.act('fetch', request))
    refusal('other session cursor', 'changed_since', await writer.act('fetch', { ...request, after }))
    refusal(
      'different columns',
      'changed_since',
      await client.act('fetch', { ...request, after, recordGrid: { ...grid, columns: ['f_2'] } }),
    )
    refusal(
      'different frozen count',
      'changed_since',
      await client.act('fetch', { ...request, after, recordGrid: { ...grid, frozen: 0 } }),
    )
    refusal(
      'different order',
      'changed_since',
      await client.act('fetch', { ...request, after, recordOrder: [order[0]] }),
    )
    const second = good(await client.act('fetch', { ...request, after })),
      last = good(await client.act('fetch', { ...request, after: idIn(second, 'next') }))
    const items = [...(first.objects ?? []), ...(second.objects ?? []), ...(last.objects ?? [])]
    record(
      'rows',
      ['Zed\tEast', 'Sam\tEast', 'Sam\tEast', 'Sam\tWest', 'Ada\t'],
      items.map((item) => item.text),
    )
    record('IDs break ties', true, (items[1]?.id ?? '') < (items[2]?.id ?? ''))
    record(
      'columns',
      true,
      items.every(
        (item) =>
          item.record?.frozen === 1 &&
          item.record.cells.map((cell) => cell.field).join(',') === 'f_2,f_1' &&
          !JSON.stringify(item).includes('Omit'),
      ),
    )
    record('terminal page', [5, true], [new Set(items.map((item) => item.id)).size, last.next === undefined])
    const hidden = good(
      await client.act('fetch', { ...request, recordGrid: { columns: ['f_2'], frozen: 0 }, limit: 10 }),
    )
    record(
      'private key order',
      ['Zed', 'Sam', 'Sam', 'Sam', 'Ada'],
      hidden.objects?.map((item) => item.text),
    )
    for (const [name, columns, frozen] of [
      ['unavailable', ['f_4'], 0],
      ['duplicate', ['f_1', 'f_1'], 0],
      ['too many frozen', ['f_2'], 2],
    ] as const)
      refusal(name, 'invalid', await client.act('fetch', { ...request, recordGrid: { columns: [...columns], frozen } }))
    refusal('wrong target', 'invalid', await client.act('fetch', { ...request, place: items[0]?.place }))
    const same = good(await client.act('fetch', read))
    record('private read', [2, true], [same.revision, JSON.stringify(same.objects) === JSON.stringify(prior.objects)])
    const recordId = idIn(items[0] ?? {})
    await boss.edit(id, [{ edit: 'setField', table, record: recordId, field: 'f_2', display: 'Text' }])
    refusal('stale cursor', 'changed_since', await client.act('fetch', { ...request, after }))
    const changed = good(await client.act('fetch', request))
    record('new revision', [3, 'Text\tEast'], [changed.revision, changed.objects?.[0]?.text])
    process.stdout.write('GRID_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((item) => item.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('T13 limits grid discovery to records hosts and reads private pages with the installed SDK [cap:RT-19] [cap:RT-32]', async () => {
  const contract = new Contract()
  for (const installed of [false, true]) {
    const fields = z
      .object({ properties: z.record(z.string(), z.unknown()) })
      .parse(contract.inputOf('fetch', new Set(installed ? ['records'] : []))).properties
    expect(Object.hasOwn(fields, 'recordGrid')).toBe(installed)
    expect(Object.hasOwn(fields, 'recordOrder')).toBe(installed)
  }
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toContainEqual([3, 'Text\tEast'])
  })
}, 120_000)
it('T16 compares projected record pages and stable ties on HTTP and MCP [cap:RT-19] [cap:RT-32]', async () => {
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
