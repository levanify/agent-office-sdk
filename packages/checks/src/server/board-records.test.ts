import { actionClient, type OfficeActionClient } from '@office/core'
import { boardFrames, contactTables } from '@office/server'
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
    { id: 'f_1', kind: 'text', label: 'Title', required: true },
    {
      id: 'f_2',
      kind: 'choice',
      label: 'Status',
      required: false,
      multiple: false,
      options: [
        { id: 'o_1', label: 'New' },
        { id: 'o_2', label: 'Done' },
      ],
    },
    { id: 'f_3', kind: 'decimal', label: 'Rank', precision: 0, unit: '', required: true },
    { id: 'f_4', kind: 'text', label: 'Owner', required: false },
  ],
}
type Connect = (who: Caller) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Connect) {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const origin = 'http://127.0.0.1:' + port
  const types = [
    contactTables({ scalarFields: true }),
    boardFrames({ layout: true, allow: (name) => ['bindRecords', 'hideFrame'].includes(name) }),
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
    const source = idIn(await boss.do('create', { type: 'records', title: 'Tasks', in: team.shared }))
    await boss.edit(source, [schema])
    const table = idIn(good(await viewer.act('fetch', { id: source, what: 'object' })).objects?.[0] ?? {})
    const add = (name: string, status: string, rank: string, who: string | null) => ({
      edit: 'addRecord',
      table,
      values: [
        { field: 'f_1', display: name },
        { field: 'f_2', display: status },
        { field: 'f_3', display: rank },
        { field: 'f_4', display: who },
      ],
    })
    await boss.edit(source, [
      add('Brief', 'o_1', '10', null),
      add('Check', 'o_2', '2', 'Finance'),
      add('Review', 'o_2', '1', 'Finance'),
    ])
    const id = idIn(await boss.do('create', { type: 'board', title: 'Sprint', in: team.shared }))
    const root = { edit: 'addFrame', x: 0, y: 0, width: 640, height: 360, clip: true, label: 'Root' }
    await boss.edit(id, [root, { ...root, label: 'Cards', x: 10, y: 30, width: 400, height: 200 }])
    const board = { id, what: 'object' } as const
    const before = good(await writer.act('fetch', board))
    const parent = idIn(before.objects?.[0] ?? {}),
      frame = idIn(before.objects?.[1] ?? {})
    await boss.edit(id, [{ edit: 'reparentFrame', id: frame, parent }])
    const binding = { source, table, group: 'f_2', order: 'f_3', fields: ['f_4', 'f_1'], measure: null }
    const link = { edit: 'bindRecords', id: frame, binding }
    const info = { id, what: 'capabilities', place: 'board.bindRecords' } as const
    const discover = good(await writer.act('fetch', info)).operations?.[0]
    record(
      'binding discovery',
      ['allowed', true, 'denied'],
      [
        discover?.permission,
        discover?.schema !== undefined,
        good(await viewer.act('fetch', info)).operations?.[0]?.permission,
      ],
    )
    refusal('tenant', 'not_found', await foreign.act('fetch', board))
    const basis = async (who: OfficeActionClient) => {
      const seen = good(await who.act('fetch', board))
      return {
        id,
        baseRevision: seen.revision,
        request: seen.request,
        seen: [seen.seen],
        edits: [link],
        changeId: owner.changeId(),
        exactRevision: true,
      }
    }
    refusal('viewer attach', 'not_allowed', await viewer.act('edit', await basis(viewer)))
    const proposal = await basis(writer)
    refusal(
      'duplicate fields',
      'invalid',
      await writer.act('edit', {
        ...proposal,
        edits: [{ ...link, binding: { ...binding, fields: ['f_1', 'f_1'] } }],
        changeId: owner.changeId(),
      }),
    )
    const pending = good(writer.prepare('edit', proposal))
    const attached = good(await pending.send()),
      attachedAgain = good(await pending.send())
    record(
      'binding retry',
      [3, 3, true],
      [attached.revision, attachedAgain.revision, attached.change === attachedAgain.change],
    )
    refusal('stale attach', 'changed_since', await writer.act('edit', { ...proposal, changeId: owner.changeId() }))
    const boardAt = { id, frame, revision: 3 }
    const grid = { columns: binding.fields, frozen: 0 },
      kanban = { group: 'f_2', rank: 'f_3' }
    const read = { id: source, place: table, what: 'object', boardAt } as const
    const cards = { ...read, recordGrid: { ...grid, kanban } }
    const page = good(await viewer.act('fetch', cards))
    record(
      'selected fields only',
      [
        ['f_4', null, 'f_1', 'Brief'],
        ['f_4', 'Finance', 'f_1', 'Review'],
        ['f_4', 'Finance', 'f_1', 'Check'],
      ],
      page.objects?.map((item) => item.record?.cells.flatMap((cell) => [cell.field, cell.value])),
    )
    record(
      'visible text',
      ['\tBrief', 'Finance\tReview', 'Finance\tCheck'],
      page.objects?.map((item) => item.text),
    )
    const grouped = { ...read, recordGrid: grid, recordGroup: { dimensions: [binding.group] } }
    const filtered = good(
      await viewer.act('fetch', {
        ...grouped,
        recordFilter: { mode: 'all', clauses: [{ field: 'f_4', equals: 'Finance' }] },
      }),
    )
    record(
      'filtered groups',
      [
        ['Review', 'o_2', 2],
        ['Check', 'o_2', 2],
      ],
      filtered.objects?.map((item) => [
        item.record?.cells[1]?.value,
        item.record?.groups?.[0]?.key,
        item.record?.groups?.[0]?.count,
      ]),
    )
    refusal(
      'different selection',
      'invalid',
      await viewer.act('fetch', { ...cards, recordGrid: { ...cards.recordGrid, columns: ['f_3'] } }),
    )
    refusal(
      'hidden filter',
      'invalid',
      await viewer.act('fetch', {
        ...grouped,
        recordFilter: { mode: 'all', clauses: [{ field: 'f_3', equals: '10' }] },
      }),
    )
    refusal('foreign read', 'not_found', await foreign.act('fetch', cards))
    const firstPage = good(await viewer.act('fetch', { ...cards, limit: 1 }))
    const after = idIn(firstPage, 'next')
    const target = idIn(page.objects?.[0] ?? {})
    const move = { record: target, destination: 'o_2', position: 1 }
    const peek = { ...read, recordGrid: { ...grid, kanban: { ...kanban, move } } }
    refusal('viewer move', 'not_allowed', await viewer.act('fetch', peek))
    const plan = good(await writer.act('fetch', peek))
    const edits = [...(plan.recordBoard?.edits ?? [])]
    record(
      'move plan',
      [
        ['f_2', 'o_2'],
        ['f_3', '2'],
        ['f_3', '3'],
      ],
      edits.map((edit) => [edit.field, edit.display]),
    )
    const submit = () => ({
      id: source,
      baseRevision: plan.revision,
      exactRevision: true,
      boardAt: { ...boardAt, move },
      request: plan.request,
      seen: [plan.seen],
      edits,
      changeId: owner.changeId(),
    })
    refusal('truncated plan', 'invalid', await writer.act('edit', { ...submit(), edits: edits.slice(0, 1) }))
    refusal(
      'stale board',
      'changed_since',
      await writer.act('edit', { ...submit(), boardAt: { ...boardAt, move, revision: 2 } }),
    )
    const update = good(writer.prepare('edit', submit()))
    const applied = good(await update.send()),
      again = good(await update.send())
    record('child retry', [3, 3, true], [applied.revision, again.revision, applied.change === again.change])
    refusal('stale child', 'changed_since', await writer.act('edit', submit()))
    const names = new Map(page.objects?.map((item) => [item.id, item.record?.cells[1]?.value]))
    const lanes = async () =>
      good(await viewer.act('fetch', cards)).recordBoard?.lanes.map((lane) => lane.ids.map((item) => names.get(item)))
    record('drop result', [[], ['Review', 'Brief', 'Check'], []], await lanes())
    record('stable Board revision', 3, good(await viewer.act('fetch', board)).revision)
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    writer = connect(owner.on(office))
    viewer = connect(reader.on(office))
    record('reopen', [[], ['Review', 'Brief', 'Check'], []], await lanes())
    const copy = good(await writer.act('fetch', { ...board, place: frame })).objects?.[0]
    record('reopened binding', true, copy?.frame?.binding?.source === source && copy.frame.binding.table === table)
    const undo = good(await writer.act('undo', { of: [idIn(applied, 'change')], changeId: owner.changeId() }))
    record('child undo', [['Brief'], ['Review', 'Check'], []], await lanes())
    good(await writer.act('undo', { of: [idIn(undo, 'change')], changeId: owner.changeId() }))
    record('child redo', [[], ['Review', 'Brief', 'Check'], []], await lanes())
    const remove = good(await writer.act('undo', { of: [idIn(attached, 'change')], changeId: owner.changeId() }))
    const absent = good(await viewer.act('fetch', { ...board, place: frame }))
    record(
      'binding undo',
      [4, true, 5],
      [
        absent.revision,
        absent.objects?.[0]?.frame?.binding === undefined,
        good(await viewer.act('fetch', { id: source, what: 'outline' })).revision,
      ],
    )
    await writer.act('undo', { of: [idIn(remove, 'change')], changeId: owner.changeId() })
    const current = boss.on(office)
    await current.edit(id, [{ edit: 'lockFrame', id: parent, locked: true }])
    refusal('locked ancestor', 'locked', await writer.act('fetch', { ...peek, boardAt: { ...boardAt, revision: 6 } }))
    await current.edit(id, [
      { edit: 'lockFrame', id: parent, locked: false },
      { edit: 'hideFrame', id: parent, hidden: true },
    ])
    refusal(
      'hidden ancestor',
      'not_allowed',
      await writer.act('fetch', { ...cards, boardAt: { ...boardAt, revision: 7 } }),
    )
    refusal('stale page', 'changed_since', await viewer.act('fetch', { ...cards, limit: 1, after }))
    process.stdout.write('BO18_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((o) => o.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('T13 A02 compares bound card moves and filtered groups on the installed SDK [cap:BO-18] [cap:BO-21] [cap:CMD-BOARD-BIND-RECORDS]', async () => {
  await withInstalledClient(async (connect) =>
    expect(await compare('sdk', () => connect)).toContainEqual([[], ['Review', 'Brief', 'Check'], []]),
  )
}, 120000)
it('T16 A02 compares bound card moves and filtered groups across HTTP and MCP [cap:BO-18] [cap:BO-21] [cap:CMD-BOARD-BIND-RECORDS]', async () => {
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
