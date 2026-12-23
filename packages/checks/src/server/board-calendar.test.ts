import { actionClient, type OfficeActionClient } from '@office/core'
import { boardFrames, contactTables } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Connect) {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const origin = 'http://127.0.0.1:' + port
  const types = [
    contactTables({ scalarFields: true }),
    boardFrames({ layout: true, allow: (name) => ['setCalendar', 'hideFrame'].includes(name) }),
  ]
  let office = openOffice(place, { origin, types })
  try {
    await office.listen({ port })
    const connect = via(origin)
    const team = await company(office, 'local'),
      { boss } = team
    const owner = await agentOf(boss),
      reader = await agentOf(await joins(office, team, 'reader', 'viewer'))
    const foreign = connect(await agentOf((await company(office, 'separate')).boss))
    let writer = connect(owner),
      viewer = connect(reader)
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
    const refusal = (operation: string, expected: string, actual: unknown) =>
      record(operation, expected, z.object({ refused: z.string() }).parse(actual).refused)
    const schema = {
      edit: 'createTable',
      label: 'Projects',
      fields: [
        { id: 'f_1', label: 'Private project', kind: 'text', required: true },
        { id: 'f_2', label: 'Start', kind: 'date', required: true },
        { id: 'f_3', label: 'Finish', kind: 'date', required: true },
      ],
    }
    const source = idIn(await boss.do('create', { type: 'records', title: 'Tasks', in: team.shared }))
    await boss.edit(source, [schema])
    const table = idIn(good(await viewer.act('fetch', { id: source, what: 'object' })).objects?.[0] ?? {})
    await boss.edit(source, [
      {
        edit: 'addRecord',
        table,
        values: [
          { field: 'f_1', display: 'Unlisted' },
          { field: 'f_2', display: '2024-02-28' },
          { field: 'f_3', display: '2024-03-01' },
        ],
      },
    ])
    const id = idIn(await boss.do('create', { type: 'board', title: 'Timeline', in: team.shared }))
    const root = { edit: 'addFrame', x: 0, y: 0, width: 640, height: 360, clip: true, label: 'Root' }
    await boss.edit(id, [root, { ...root, label: 'Tasks', width: 500, height: 250 }])
    const board = { id, what: 'object' } as const
    const found = good(await writer.act('fetch', board)).objects
    const parent = idIn(found?.find((o) => o.text === 'Root') ?? {}),
      frame = idIn(found?.find((o) => o.text === 'Tasks') ?? {})
    await boss.edit(id, [{ edit: 'reparentFrame', id: frame, parent }])
    const info = { id, what: 'capabilities', place: 'board.setCalendar' } as const
    const discover = good(await writer.act('fetch', info)).operations?.[0]
    record(
      'discovery',
      ['allowed', true, 'denied'],
      [
        discover?.permission,
        discover?.schema !== undefined,
        good(await viewer.act('fetch', info)).operations?.[0]?.permission,
      ],
    )
    const read = async () => good(await writer.act('fetch', { ...board, place: frame }))
    const change = async (calendar: unknown, who = writer) => {
      const seen = good(await who.act('fetch', { ...board, place: frame }))
      return {
        id,
        baseRevision: seen.revision,
        request: seen.request,
        seen: [seen.seen],
        exactRevision: true,
        edits: [{ edit: 'setCalendar', id: frame, calendar }],
        changeId: owner.changeId(),
      }
    }
    const calendar = { kind: 'records', source, table, start: 'f_2', end: 'f_3' }
    refusal('viewer attach', 'not_allowed', await viewer.act('edit', await change(calendar, viewer)))
    refusal('same endpoints', 'invalid', await writer.act('edit', await change({ ...calendar, start: 'f_3' })))
    const attach = good(writer.prepare('edit', await change(calendar)))
    const applied = good(await attach.send())
    record('attach retry', [3, true], [applied.revision, good(await attach.send()).change === applied.change])
    const boardAt = { id, frame, revision: 3 }
    const window = {
      from: '2024-02-29',
      through: '2024-03-03',
      start: 'f_2',
      end: 'f_3',
      timezone: 'UTC',
      scale: 'day',
      mode: 'gantt',
    } as const
    const grid = { columns: ['f_2', 'f_3'], frozen: 0, schedule: window }
    const request = { id: source, what: 'object', place: table, recordGrid: grid, boardAt } as const
    const bar = (page: Awaited<ReturnType<typeof read>>) =>
      page.recordSchedule?.entries.map((e) => [e.offset, e.days, e.lane, e.start, e.end])
    const page = good(await viewer.act('fetch', request))
    const before = [[0, 2, 0, '2024-02-28', '2024-03-01']]
    record('clipped', before, bar(page))
    record(
      'private title',
      [true, ['f_2', 'f_3']],
      [!JSON.stringify(page.objects).includes('Unlisted'), page.objects?.[0]?.record?.cells.map((c) => c.field)],
    )
    refusal('tenant', 'not_found', await foreign.act('fetch', request))
    refusal(
      'more fields',
      'invalid',
      await writer.act('fetch', { ...request, recordGrid: { ...grid, columns: ['f_1', ...grid.columns] } }),
    )
    refusal(
      'swapped dates',
      'invalid',
      await writer.act('fetch', {
        ...request,
        recordGrid: { ...grid, schedule: { ...window, start: 'f_3', end: 'f_2' } },
      }),
    )
    const target = idIn(page.objects?.[0] ?? {})
    const resize = { record: target, start: '2024-03-01', end: '2024-03-02' }
    const schedule = { ...window, resize }
    const preview = { ...request, recordGrid: { ...grid, schedule } }
    refusal('viewer preview', 'not_allowed', await viewer.act('fetch', preview))
    const planned = good(await writer.act('fetch', preview))
    const edits = [...(planned.recordSchedule?.edits ?? [])]
    record(
      'date changes',
      [
        ['f_2', resize.start, true],
        ['f_3', resize.end, true],
      ],
      edits.map((e) => [e.field, e.display, e.record === target]),
    )
    const submit = () => ({
      id: source,
      baseRevision: planned.revision,
      exactRevision: true,
      boardAt: { ...boardAt, schedule },
      request: planned.request,
      seen: [planned.seen],
      edits,
      changeId: owner.changeId(),
    })
    refusal('truncated', 'invalid', await writer.act('edit', { ...submit(), edits: edits.slice(1) }))
    refusal(
      'stale board',
      'changed_since',
      await writer.act('edit', { ...submit(), boardAt: { ...boardAt, schedule, revision: 2 } }),
    )
    const update = good(writer.prepare('edit', submit()))
    const done = good(await update.send())
    record('child retry', [3, true], [done.revision, good(await update.send()).change === done.change])
    refusal('stale records', 'changed_since', await writer.act('edit', submit()))
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    writer = connect(owner.on(office))
    viewer = connect(reader.on(office))
    const inspect = async () => bar(good(await viewer.act('fetch', request)))
    const after = [[1, 2, 0, resize.start, resize.end]]
    record('reopen', after, await inspect())
    const reopened = await read()
    const active = reopened.objects?.[0]?.frame?.calendar
    record(
      'board unchanged',
      [3, true],
      [reopened.revision, active?.kind === 'records' && active.source === source && active.table === table],
    )
    const undo = async (ref: string) => good(await writer.act('undo', { of: [ref], changeId: owner.changeId() }))
    const undone = await undo(idIn(done, 'change'))
    record('undo child', before, await inspect())
    await undo(idIn(undone, 'change'))
    record('redo child', after, await inspect())
    const tasks = [
      { id: 'r_1', label: 'Design', start: '2024-02-28', end: '2024-02-29', lane: 0 },
      { id: 'r_2', label: 'Build', start: '2024-03-01', end: '2024-03-02', lane: 1 },
    ]
    const links = [{ from: 'r_1', to: 'r_2', lag: 0 }]
    const plan = { kind: 'standalone', tasks, links }
    refusal(
      'cycle',
      'invalid',
      await writer.act('edit', await change({ ...plan, links: [...links, { from: 'r_2', to: 'r_1', lag: 0 }] })),
    )
    good(await writer.act('edit', await change(plan)))
    const local = async () => {
      const found = (await read()).objects?.[0]?.frame?.calendar
      return found?.kind === 'standalone' ? found.tasks.map((item) => [item.start, item.end, item.lane]) : undefined
    }
    const shift = { kind: 'resize', id: 'r_1', start: '2024-02-29', end: '2024-03-02' }
    refusal('bad day', 'invalid', await writer.act('edit', await change({ ...shift, start: '2024-02-30' })))
    const pending = good(writer.prepare('edit', await change(shift)))
    const moved = good(await pending.send())
    record('standalone retry', [5, true], [moved.revision, good(await pending.send()).change === moved.change])
    record(
      'reflow',
      [
        [shift.start, shift.end, 0],
        ['2024-03-03', '2024-03-04', 1],
      ],
      await local(),
    )
    await undo(idIn(moved, 'change'))
    record(
      'undo reflow',
      tasks.map((t) => [t.start, t.end, t.lane]),
      await local(),
    )
    good(await writer.act('edit', await change(calendar)))
    const current = boss.on(office)
    await current.edit(id, [{ edit: 'lockFrame', id: parent, locked: true }])
    const locked = { ...boardAt, revision: 8 }
    record('locked view', after, bar(good(await viewer.act('fetch', { ...request, boardAt: locked }))))
    refusal('locked ancestor', 'locked', await writer.act('fetch', { ...preview, boardAt: locked }))
    await current.edit(id, [
      { edit: 'lockFrame', id: parent, locked: false },
      { edit: 'hideFrame', id: parent, hidden: true },
    ])
    refusal(
      'hidden ancestor',
      'not_allowed',
      await writer.act('fetch', { ...request, boardAt: { ...boardAt, revision: 9 } }),
    )
    process.stdout.write('BO19_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((o) => o.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('T13 A02 compares nested Board schedule resize and standalone dependency reflow on the installed SDK [cap:BO-19] [cap:BO-19-EXT] [cap:CMD-BOARD-SET-CALENDAR]', async () => {
  await withInstalledClient(async (connect) =>
    expect(await compare('sdk', () => connect)).toContainEqual([
      ['2024-02-29', '2024-03-02', 0],
      ['2024-03-03', '2024-03-04', 1],
    ]),
  )
}, 120000)
it('T16 A02 compares nested Board schedule resize and standalone dependency reflow across HTTP and MCP [cap:BO-19] [cap:BO-19-EXT] [cap:CMD-BOARD-SET-CALENDAR]', async () => {
  const http = await compare(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await compare(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120000)
