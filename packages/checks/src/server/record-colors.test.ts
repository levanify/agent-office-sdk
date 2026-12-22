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
    const paid = { field: 'f_2', equals: true }
    const unpaid = { field: 'f_2', equals: false }
    const east = { field: 'f_1', equals: 'East' }
    const unset = { field: 'f_2', equals: null }
    const warn = {
      color: '#aa3300',
      when: { mode: 'all', clauses: [{ mode: 'any', clauses: [unpaid, unset] }, east] },
    } as const
    const alt = { color: '#1122ff', when: { mode: 'all', clauses: [east] } } as const
    const yes = { color: '#445566', when: { mode: 'all', clauses: [paid] } } as const
    const grid = { columns: ['f_1', 'f_2'], frozen: 1, rules: [warn, alt, yes] }
    const request = {
      ...read,
      recordGrid: grid,
      recordGroup: { dimensions: ['f_1'] },
      recordOrder: [
        { field: 'f_1', direction: 'asc' as const },
        { field: 'f_2', direction: 'asc' as const },
      ],
    }
    const first = good(await client.act('fetch', { ...request, limit: 1 }))
    const after = idIn(first, 'next')
    refusal('foreign tenant', 'not_found', await remote.act('fetch', request))
    const changed = { ...grid, rules: [alt, warn, yes] }
    refusal(
      'different rule order',
      'changed_since',
      await client.act('fetch', { ...request, recordGrid: changed, after, limit: 1 }),
    )
    const lines = good(await client.act('fetch', request))
    const highlights = (reply: typeof lines) => reply.objects?.map((r) => r.record?.highlight ?? null)
    const amber = { color: warn.color, priority: 1 }
    const dark = { color: yes.color, priority: 3 }
    record('first match', [amber, amber, amber, dark, null], highlights(lines))
    record(
      'grouped totals',
      [3, 3, 3, 2, 2],
      lines.objects?.map((r) => r.record?.groups?.[0]?.count),
    )
    record(
      'projected frozen',
      true,
      lines.objects?.every((r) => r.record?.frozen === 1 && r.record.cells.length === 2),
    )
    const second = good(await client.act('fetch', { ...request, limit: 1, after }))
    record('next page', [amber], highlights(second))
    const reordered = good(
      await client.act('fetch', { ...request, recordGrid: changed, recordFilter: { mode: 'all', clauses: [east] } }),
    )
    record(
      'priority order',
      Array.from({ length: 3 }, () => ({ color: alt.color, priority: 1 })),
      highlights(reordered),
    )
    for (const [name, rules] of [
      ['bad color', [{ ...warn, color: 'orange' }]],
      ['wrong comparison', [{ ...yes, when: { mode: 'all', clauses: [{ field: 'f_2', equals: 'true' }] } }]],
      ['unknown field', [{ ...yes, when: { mode: 'all', clauses: [{ field: 'f_9', equals: 'Lost' }] } }]],
      ['empty rules', []],
      ['too many rules', Array.from({ length: 65 }, () => yes)],
    ] as const)
      refusal(name, 'invalid', await client.act('fetch', { ...request, recordGrid: { ...grid, rules } }))
    refusal(
      'hidden condition',
      'invalid',
      await client.act('fetch', { ...request, recordGrid: { ...grid, columns: ['f_1'], rules: [warn] } }),
    )
    const firstRow = lines.objects?.[0]
    const row = idIn(firstRow ?? {})
    refusal(
      'individual record',
      'invalid',
      await client.act('fetch', { ...read, recordGrid: grid, place: table + '/' + row }),
    )
    const original = good(await writer.act('fetch', read))
    record(
      'private rules',
      [2, true],
      [original.revision, JSON.stringify(original.objects) === JSON.stringify(prior.objects)],
    )
    const edit = { edit: 'setField', table, record: row, field: 'f_2', display: 'true' }
    refusal(
      'viewer write',
      'not_allowed',
      await client.act('edit', {
        id,
        edits: [edit],
        request: first.request,
        seen: [first.seen],
        baseRevision: first.revision,
        changeId: agent.changeId(),
      }),
    )
    const before = good(await writer.act('fetch', { id, what: 'outline' }))
    const attempt = good(
      writer.prepare('edit', {
        id,
        edits: [edit],
        request: before.request,
        seen: [before.seen],
        baseRevision: before.revision,
        changeId: boss.changeId(),
      }),
    )
    const sent = good(await attempt.send())
    const again = good(await attempt.send())
    record('retry', [3, 3, true], [sent.revision, again.revision, idIn(sent, 'change') === idIn(again, 'change')])
    refusal('stale cursor', 'changed_since', await client.act('fetch', { ...request, limit: 1, after }))
    const winning = async () =>
      good(await client.act('fetch', request)).objects?.find((r) => r.id === row)?.record?.highlight
    record('new winner', { color: alt.color, priority: 2 }, await winning())
    const undo = good(await writer.act('undo', { of: [idIn(sent, 'change')], changeId: boss.changeId() }))
    record('undo', amber, await winning())
    good(await writer.act('undo', { of: [idIn(undo, 'change')], changeId: boss.changeId() }))
    record('redo', { color: alt.color, priority: 2 }, await winning())
    const exported = good(await client.act('download', { id, format: 'records' }))
    const bytes = new Uint8Array(await (await fetch(idIn(exported, 'url'))).arrayBuffer())
    const session = good(
      tables.open(bytes, {
        context: () => {
          throw Error('Read only')
        },
      }),
    )
    const reopened = good(session.page(table)).rows.find((r) => r.id === row)
    record(
      'exported value',
      [true, false],
      [reopened?.cells[1]?.value, new TextDecoder().decode(bytes).includes(warn.color)],
    )
    process.stdout.write('COLOR_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((item) => item.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('T13 checks ordered private highlights against the installed SDK [cap:RT-34]', async () => {
  const contract = new Contract()
  for (const installed of [false, true]) {
    const fields = z
      .object({ properties: z.record(z.string(), z.unknown()) })
      .parse(contract.inputOf('fetch', new Set(installed ? ['records'] : []))).properties
    expect(JSON.stringify(fields['recordGrid'] ?? {}).includes('rules')).toBe(installed)
  }
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toContainEqual([true, false])
  })
}, 120_000)
it('T16 compares conditional color projections on HTTP and MCP [cap:RT-34]', async () => {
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
