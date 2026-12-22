import { actionClient, type OfficeActionClient } from '@office/core'
import { tables, projectSchedule, type TableEdit } from '@office/table'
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
      from: '2024-02-28',
      through: '2024-03-12',
      timezone: 'America/New_York',
      mode: 'gantt' as const,
      scale: 'day' as const,
    }
    const grid = { columns: ['f_1', 'f_2', 'f_3'], frozen: 0, schedule }
    const request = { ...read, recordGrid: grid }

    const get = (name: string) => idIn(prior.objects?.find((row) => row.record?.cells[0]?.value === name) ?? {})
    const a = get('A'),
      b = get('B'),
      c = get('C')
    const fields = { table, start: 'f_2', end: 'f_3' }
    const freeze = { edit: 'freezeBaseline', ...fields } satisfies TableEdit
    const edge = (from: string, to: string, lag = 0) => ({ kind: 'finishToStart' as const, from, to, lag })
    const links = [edge(a, b, 1), edge(b, c)]
    const set = { edit: 'setDependencies', ...fields, links } satisfies TableEdit
    const snapshot = async () => good(await client.act('fetch', request))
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
    for (const cmd of [freeze, set]) {
      const place = 'records.' + cmd.edit
      const op = good(await writer.act('fetch', { id, what: 'capabilities', place })).operations?.[0]
      record(
        cmd.edit + ' discovery',
        [place, 'allowed', true],
        [op?.id, op?.permission, JSON.stringify(op?.schema ?? {}).includes('start')],
      )
      refusal(cmd.edit + ' viewer', 'not_allowed', await (await prepare(client, cmd)).send())
      refusal(cmd.edit + ' missing', 'deleted', await (await prepare(writer, { ...cmd, table: 't_gone' })).send())
      refusal(cmd.edit + ' malformed', 'invalid', await (await prepare(writer, { ...cmd, start: 'f_1' })).send())
    }
    refusal('tenant', 'not_found', await remote.act('fetch', request))
    for (const [name, bad] of [
      ['cycle', [...links, edge(c, a)]],
      ['self', [edge(a, a)]],
      ['duplicate', [edge(a, b), edge(a, b)]],
      ['unknown', [edge(a, 'r_missing')]],
      ['unscheduled', [edge(a, get('D'))]],
    ] as const) {
      refusal(name, 'invalid', await (await prepare(writer, { ...set, links: bad })).send())
    }
    const old = await prepare(writer, set)
    const capture = await twice(freeze, 3)
    refusal('stale link', 'changed_since', await old.send())
    const baseline = idIn((await snapshot()).recordSchedule ?? {}, 'baseline')
    record(
      'frozen date',
      { start: '2024-02-29', end: '2024-03-01', startDays: 0, endDays: 0 },
      (await snapshot()).recordSchedule?.entries[1]?.baseline,
    )
    const removed = await reverse(capture)
    record('undo baseline', true, (await snapshot()).recordSchedule?.baseline === undefined)
    const stale = await prepare(writer, freeze)
    await reverse(removed)
    record('redo baseline', true, (await snapshot()).recordSchedule?.baseline === baseline)
    refusal('stale capture', 'changed_since', await stale.send())
    refusal('immutable', 'invalid', await (await prepare(writer, freeze)).send())
    refusal(
      'remove captured',
      'invalid',
      await (await prepare(writer, { edit: 'deleteRecord', table, record: a })).send(),
    )
    const linked = await twice(set, 6)
    const view = await snapshot()
    record('link order', true, JSON.stringify(view.recordSchedule?.links) === JSON.stringify(links))
    const shifted = [null, { start: '2024-03-03', end: '2024-03-04' }, { start: '2024-03-05', end: '2024-03-05' }]
    record(
      'pending dates',
      shifted,
      view.recordSchedule?.entries.map((item) => item.proposal ?? null),
    )
    const empty = await reverse(linked)
    record(
      'undo links',
      [true, 0],
      [(await snapshot()).recordSchedule?.baseline === baseline, (await snapshot()).recordSchedule?.links?.length ?? 0],
    )
    await reverse(empty)
    const preview = { ...request, recordGrid: { ...grid, schedule: { ...schedule, preview: true as const } } }
    refusal('viewer preview', 'not_allowed', await client.act('fetch', preview))
    refusal(
      'hidden successor',
      'invalid',
      await writer.act('fetch', {
        ...request,
        recordGrid: { ...grid, schedule: { ...schedule, preview: true, through: '2024-03-01' } },
      }),
    )
    refusal(
      'mixed resize',
      'invalid',
      await writer.act('fetch', {
        ...request,
        recordGrid: {
          ...grid,
          schedule: { ...schedule, preview: true, resize: { record: a, start: '2024-02-28', end: '2024-02-29' } },
        },
      }),
    )
    const proposed = good(await writer.act('fetch', preview))
    record(
      'redo links',
      shifted,
      proposed.recordSchedule?.entries.map((item) => item.proposal ?? null),
    )
    const edits = proposed.recordSchedule?.edits ?? []
    record(
      'moves',
      [
        [true, 'f_2', '2024-03-03'],
        [true, 'f_3', '2024-03-04'],
        [true, 'f_2', '2024-03-05'],
        [true, 'f_3', '2024-03-05'],
      ],
      edits.map((e, i) => [e.record === (i < 2 ? b : c), e.field, e.display]),
    )
    const untouched = await snapshot()
    record(
      'read only',
      [8, true],
      [untouched.revision, JSON.stringify(untouched.objects) === JSON.stringify(view.objects)],
    )
    const change = {
      id,
      edits: [...edits],
      baseRevision: proposed.revision,
      exactRevision: true,
      seen: [proposed.seen],
      request: proposed.request,
    }
    const step = good(writer.prepare('edit', { ...change, changeId: boss.changeId() }))
    const applied = good(await step.send())
    record('apply retry', [9, 9], [applied.revision, good(await step.send()).revision])
    refusal('stale apply', 'changed_since', await writer.act('edit', { ...change, changeId: boss.changeId() }))
    const now = await snapshot()
    record('no pending changes', [], good(await writer.act('fetch', preview)).recordSchedule?.edits)
    const dates = now.recordSchedule?.entries.map((item) => [
      item.start,
      item.end,
      item.baseline?.startDays,
      item.baseline?.endDays,
    ])
    record(
      'drift',
      [
        ['2024-02-28', '2024-03-01', 0, 0],
        ['2024-03-03', '2024-03-04', 3, 3],
        ['2024-03-05', '2024-03-05', 3, 3],
      ],
      dates,
    )
    record('preserved baseline', true, now.recordSchedule?.baseline === baseline)
    const download = good(await client.act('download', { id, format: 'records' }))
    const bytes = new Uint8Array(await (await fetch(idIn(download, 'url'))).arrayBuffer())
    const session = good(
      tables.open(bytes, {
        context: () => {
          throw Error('Read only')
        },
      }),
    )

    const source = Array.from(session.reader?.tables.values() ?? [])[0]
    if (source === undefined) throw Error('Missing exported table')
    const local = good(projectSchedule(source, schedule))
    record(
      'reopened dates',
      dates,
      local.entries.map((item) => [item.start, item.end, item.baseline?.startDays, item.baseline?.endDays]),
    )
    record(
      'retained schedule',
      [true, true],
      [local.baseline === baseline, JSON.stringify(local.links) === JSON.stringify(links)],
    )
    record(
      'scalar import',
      true,
      'snapshot' in contactTables({ scalarFields: true }).readOffice(bytes, 'Tasks.records'),
    )
    refusal('disabled import', 'invalid', contactTables().readOffice(bytes, 'Tasks.records'))
    const back = await reverse(idIn(applied, 'change'))
    record(
      'undo movement',
      shifted,
      (await snapshot()).recordSchedule?.entries.map((item) => item.proposal ?? null),
    )
    await reverse(back)
    record(
      'redo movement',
      true,
      JSON.stringify((await snapshot()).recordSchedule) === JSON.stringify(now.recordSchedule),
    )
    process.stdout.write('PLANNING_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((item) => item.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('T13 links task dates and inspects frozen baselines using the installed SDK [cap:RT-25] [cap:RT-26] [cap:CMD-RECORDS-SET-DEPENDENCIES] [cap:CMD-RECORDS-FREEZE-BASELINE]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toContainEqual([9, 9])
  })
}, 120_000)
it('T16 compares task links, successor previews and frozen date drift on HTTP and MCP [cap:RT-25] [cap:RT-26] [cap:CMD-RECORDS-SET-DEPENDENCIES] [cap:CMD-RECORDS-FREEZE-BASELINE]', async () => {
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
