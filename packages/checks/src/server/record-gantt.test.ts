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

    const schedule = {
      start: 'f_2',
      end: 'f_3',
      from: '2024-02-29',
      through: '2024-03-12',
      timezone: 'America/New_York',
      mode: 'gantt' as const,
      scale: 'day' as const,
    }
    const grid = { columns: ['f_1', 'f_2', 'f_3'], frozen: 0, schedule }
    const request = { ...read, recordGrid: grid }
    const target = idIn(prior.objects?.find((row) => row.record?.cells[0]?.value === 'A') ?? {})
    const first = good(await client.act('fetch', { ...request, limit: 2 }))
    const after = idIn(first, 'next')
    const second = good(await client.act('fetch', { ...request, limit: 2, after }))
    const page = (reply: typeof first) =>
      reply.recordSchedule?.entries.map(({ id: row, lane, offset, days, start, end }, i) => [
        reply.objects?.[i]?.id === row ? reply.objects[i].record?.cells[0]?.display : null,
        lane,
        offset,
        days,
        start,
        end,
      ])
    record(
      'task count',
      [3, 3, 13],
      [first.recordSchedule?.total, first.recordSchedule?.lanes, first.recordSchedule?.days],
    )
    record(
      'clipped',
      [
        ['A', 0, 0, 2, '2024-02-28', '2024-03-01'],
        ['B', 1, 0, 2, '2024-02-29', '2024-03-01'],
      ],
      page(first),
    )
    record('third task', [['C', 2, 2, 1, '2024-03-02', '2024-03-02']], page(second))
    record(
      'view only',
      [2, true, true],
      [second.revision, second.next === undefined, first.recordSchedule?.edits === undefined],
    )
    refusal('cursor caller', 'changed_since', await writer.act('fetch', { ...request, limit: 2, after }))
    refusal(
      'cursor scale',
      'changed_since',
      await client.act('fetch', {
        ...request,
        recordGrid: { ...grid, schedule: { ...schedule, scale: 'month' } },
        limit: 2,
        after,
      }),
    )
    refusal('foreign tenant', 'not_found', await remote.act('fetch', request))
    refusal(
      'hidden date',
      'invalid',
      await client.act('fetch', { ...request, recordGrid: { ...grid, columns: ['f_1', 'f_2'] } }),
    )
    refusal(
      'ordered',
      'invalid',
      await client.act('fetch', { ...request, recordOrder: [{ field: 'f_2', direction: 'asc' }] }),
    )
    refusal('single row', 'invalid', await client.act('fetch', { ...request, place: table + '/' + target }))

    const resize = { record: target, start: '2024-02-28', end: '2024-03-03' }
    const plan = (change: typeof resize) => ({
      ...read,
      recordGrid: { ...grid, schedule: { ...schedule, resize: change } },
    })
    refusal('viewer resize', 'not_allowed', await client.act('fetch', plan(resize)))
    refusal('unknown row', 'not_allowed', await writer.act('fetch', plan({ ...resize, record: 'r_missing' })))
    refusal('reversed', 'invalid', await writer.act('fetch', plan({ ...resize, end: '2024-02-27' })))
    refusal('unknown date', 'invalid', await writer.act('fetch', plan({ ...resize, end: '2024-02-30' })))
    refusal(
      'not gantt',
      'invalid',
      await writer.act('fetch', {
        ...read,
        recordGrid: { ...grid, schedule: { ...schedule, mode: 'timeline', resize } },
      }),
    )
    refusal(
      'move and resize',
      'invalid',
      await writer.act('fetch', {
        ...read,
        recordGrid: { ...grid, schedule: { ...schedule, resize, move: { record: target, day: '2024-03-02' } } },
      }),
    )
    for (const scale of ['week', 'month'] as const) {
      const reply = good(
        await client.act('fetch', { ...request, limit: 2, recordGrid: { ...grid, schedule: { ...schedule, scale } } }),
      )
      record('scale ' + scale, page(first), page(reply))
    }
    record(
      'same dates',
      [],
      good(await writer.act('fetch', plan({ ...resize, end: '2024-03-01' }))).recordSchedule?.edits,
    )
    const both = good(await writer.act('fetch', plan({ ...resize, start: '2024-02-29' })))
    record(
      'both edges',
      [
        ['f_2', '2024-02-29'],
        ['f_3', '2024-03-03'],
      ],
      both.recordSchedule?.edits?.map((e) => [e.field, e.display]),
    )
    const proposal = good(await writer.act('fetch', plan(resize)))
    const edits = proposal.recordSchedule?.edits ?? []
    record(
      'only finish',
      [['f_3', '2024-03-03', true]],
      edits.map((e) => [e.field, e.display, e.record === target]),
    )
    const unchanged = good(await client.act('fetch', read))
    record(
      'private read',
      [true, 2, true],
      [
        unchanged.recordSchedule === undefined,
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
    refusal('stale resize', 'changed_since', await stale.send())
    refusal('stale cursor', 'changed_since', await client.act('fetch', { ...request, after, limit: 2 }))
    const current = good(await client.act('fetch', request))

    const moved = [
      ['A', 0, 0, 4, '2024-02-28', '2024-03-03'],
      ['B', 1, 0, 2, '2024-02-29', '2024-03-01'],
      ['C', 2, 2, 1, '2024-03-02', '2024-03-02'],
    ]
    record('longer task', moved, page(current))
    const download = good(await client.act('download', { id, format: 'records' }))
    const bytes = new Uint8Array(await (await fetch(idIn(download, 'url'))).arrayBuffer())
    const session = good(
      tables.open(bytes, {
        context: () => {
          throw Error('Read only')
        },
      }),
    )

    const rows = good(session.query(table, {}))
    record(
      'reopened',
      ['A', '2024-02-28', '2024-03-03'],
      rows.find((row) => row.id === target)?.cells.map((cell) => cell.display),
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
    await boss.edit(id, [add('Incomplete', '2024-03-02', null)])
    refusal('incomplete dates', 'invalid', await client.act('fetch', request))
    process.stdout.write('GANTT_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((item) => item.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('T13 resizes a Gantt task and restores its date using the installed SDK [cap:RT-24]', async () => {
  const contract = new Contract()
  for (const installed of [false, true]) {
    const fields = z
      .object({ properties: z.record(z.string(), z.unknown()) })
      .parse(contract.inputOf('fetch', new Set(installed ? ['records'] : []))).properties
    expect(JSON.stringify(fields['recordGrid'] ?? {}).includes('resize')).toBe(installed)
  }
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toContainEqual(['done', 4, true])
  })
}, 120_000)
it('T16 compares Gantt zooms and date edits on HTTP and MCP [cap:RT-24]', async () => {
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
