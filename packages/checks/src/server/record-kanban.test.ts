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
  label: 'Tasks',
  fields: [
    { id: 'f_1', kind: 'text', label: 'Name', required: true },
    {
      id: 'f_2',
      kind: 'choice',
      label: 'Stage',
      required: false,
      multiple: false,
      options: [
        { id: 'o_1', label: 'New' },
        { id: 'o_2', label: 'Done' },
      ],
    },
    { id: 'f_3', kind: 'decimal', label: 'Rank', precision: 0, unit: '', required: true },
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
    const add = (name: string, lane: string | null, rank: string) => ({
      edit: 'addRecord',
      table,
      values: [
        { field: 'f_1', display: name },
        { field: 'f_2', display: lane },
        { field: 'f_3', display: rank },
      ],
    })
    await boss.edit(id, [add('A', 'o_1', '1'), add('B', 'o_2', '10'), add('C', 'o_2', '2'), add('D', null, '1')])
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

    const kanban = { group: 'f_2', rank: 'f_3' }
    const grid = { columns: ['f_1', 'f_2', 'f_3'], frozen: 0, kanban }
    const request = { ...read, recordGrid: grid }
    const names = new Map(prior.objects?.map((row) => [row.id, row.record?.cells[0]?.value]))
    const target = idIn(prior.objects?.find((row) => row.record?.cells[0]?.value === 'A') ?? {})
    const first = good(await client.act('fetch', { ...request, limit: 2 }))
    const after = idIn(first, 'next')
    const second = good(await client.act('fetch', { ...request, limit: 2, after }))
    const page = (reply: typeof first) => [
      reply.objects?.map((row) => names.get(row.id)),
      reply.recordBoard?.lanes.map((lane) => [lane.label, lane.count, lane.ids.map((row) => names.get(row))]),
    ]
    record(
      'first page',
      [
        ['A', 'C'],
        [
          ['New', 1, ['A']],
          ['Done', 2, ['C']],
          ['', 1, []],
        ],
      ],
      page(first),
    )
    record(
      'last page',
      [
        ['B', 'D'],
        [
          ['New', 1, []],
          ['Done', 2, ['B']],
          ['', 1, ['D']],
        ],
      ],
      page(second),
    )
    record(
      'view only',
      [2, true, true],
      [second.revision, second.next === undefined, first.recordBoard?.edits === undefined],
    )
    refusal('cursor caller', 'changed_since', await writer.act('fetch', { ...request, limit: 2, after }))
    refusal(
      'cursor view',
      'changed_since',
      await client.act('fetch', { ...request, recordGrid: { ...grid, frozen: 1 }, limit: 2, after }),
    )
    refusal('foreign tenant', 'not_found', await remote.act('fetch', request))
    refusal('hidden rank', 'invalid', await client.act('fetch', { ...read, recordGrid: { ...grid, columns: ['f_2'] } }))
    refusal(
      'wrong group',
      'invalid',
      await client.act('fetch', { ...read, recordGrid: { ...grid, kanban: { ...kanban, group: 'f_1' } } }),
    )
    refusal(
      'filtered',
      'invalid',
      await client.act('fetch', {
        ...request,
        recordFilter: { mode: 'all', clauses: [{ field: 'f_1', equals: 'A' }] },
      }),
    )
    refusal(
      'ordered',
      'invalid',
      await client.act('fetch', { ...request, recordOrder: [{ field: 'f_1', direction: 'asc' }] }),
    )
    refusal('grouped', 'invalid', await client.act('fetch', { ...request, recordGroup: { dimensions: ['f_2'] } }))
    refusal('single card', 'invalid', await client.act('fetch', { ...request, place: table + '/' + target }))
    const move = { record: target, destination: 'o_2', position: 1 }
    function plan(destination: string | null, position: number, card = target) {
      return { ...read, recordGrid: { ...grid, kanban: { ...kanban, move: { record: card, destination, position } } } }
    }
    refusal('viewer move', 'not_allowed', await client.act('fetch', plan('o_2', 1)))
    refusal('unknown card', 'not_allowed', await writer.act('fetch', plan(null, 0, 'r_unknown')))
    refusal('unknown lane', 'invalid', await writer.act('fetch', plan('o_9', 1)))
    refusal('invalid position', 'invalid', await writer.act('fetch', plan('o_2', 3)))
    const proposal = good(await writer.act('fetch', plan(move.destination, move.position)))
    const edits = proposal.recordBoard?.edits ?? []
    record(
      'planned batch',
      [
        ['A', 'f_2', 'o_2'],
        ['C', 'f_3', '1'],
        ['A', 'f_3', '2'],
        ['B', 'f_3', '3'],
      ],
      edits.map((e) => [names.get(e.record), e.field, e.display]),
    )
    const unchanged = good(await client.act('fetch', read))
    record(
      'private read',
      [true, 2, true],
      [
        unchanged.recordBoard === undefined,
        unchanged.revision,
        JSON.stringify(unchanged.objects) === JSON.stringify(prior.objects),
      ],
    )
    const change = {
      id,
      edits: [...edits],
      exactRevision: true,
      baseRevision: proposal.revision,
      request: proposal.request,
      seen: [proposal.seen],
    }
    refusal(
      'viewer write',
      'not_allowed',
      await client.act('edit', { ...change, request: first.request, seen: [first.seen], changeId: agent.changeId() }),
    )
    const update = good(writer.prepare('edit', { ...change, changeId: boss.changeId() }))
    const stale = good(writer.prepare('edit', { ...change, changeId: boss.changeId() }))
    const applied = good(await update.send()),
      again = good(await update.send())
    record('retry', [3, 3, true], [applied.revision, again.revision, idIn(applied, 'change') === idIn(again, 'change')])
    refusal('stale drop', 'changed_since', await stale.send())
    refusal('stale cursor', 'changed_since', await client.act('fetch', { ...request, after, limit: 2 }))
    const current = good(await client.act('fetch', request))
    const moved = [
      ['C', 'A', 'B', 'D'],
      [
        ['New', 0, []],
        ['Done', 3, ['C', 'A', 'B']],
        ['', 1, ['D']],
      ],
    ]
    record('updated order', moved, page(current))
    record(
      'renumber',
      ['1', '2', '3', '1'],
      current.objects?.map((row) => row.record?.cells[2]?.display),
    )
    const repeat = good(await writer.act('fetch', plan('o_2', 1)))
    record('same position', [], repeat.recordBoard?.edits)
    const unassign = good(await writer.act('fetch', plan(null, 1)))
    record(
      'unassign',
      [['f_2', null]],
      unassign.recordBoard?.edits?.map((e) => [e.field, e.display]),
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

    const rows = good(session.query(table, { order: [{ field: 'f_3', direction: 'asc' }] }))
    record(
      'reopened order',
      ['C', 'A', 'B'],
      rows.filter((row) => row.cells[1]?.value === 'o_2').map((row) => row.cells[0]?.display),
    )
    const undo = good(await writer.act('undo', { of: [idIn(applied, 'change')], changeId: boss.changeId() }))
    const restored = good(await client.act('fetch', read))
    record(
      'undo',
      ['done', 4, true],
      [undo.status, restored.revision, JSON.stringify(restored.objects) === JSON.stringify(prior.objects)],
    )
    await writer.act('undo', { of: [idIn(undo, 'change')], changeId: boss.changeId() })
    record('redo', moved, page(good(await client.act('fetch', request))))
    process.stdout.write('KANBAN_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((item) => item.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('T13 plans and commits a single reversible Kanban move using the installed SDK [cap:RT-20]', async () => {
  const contract = new Contract()
  for (const installed of [false, true]) {
    const fields = z
      .object({ properties: z.record(z.string(), z.unknown()) })
      .parse(contract.inputOf('fetch', new Set(installed ? ['records'] : []))).properties
    expect(JSON.stringify(fields['recordGrid'] ?? {}).includes('kanban')).toBe(installed)
  }
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toContainEqual(['done', 4, true])
  })
}, 120_000)
it('T16 compares grouped lanes and rank updates on HTTP and MCP [cap:RT-20]', async () => {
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
