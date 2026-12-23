import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { joinedTypes } from '@office/server'
import { type WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'
import { sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
type Observation = {
  readonly operation: string
  readonly expected: unknown
  readonly actual: unknown
  readonly surface: string
}

const range = 'Sheet1!A1:C6',
  values = [
    ['Product', 'Price', 'Region', 'Subtotal', 'Visible'],
    ['pen', 2, 'West', '=SUBTOTAL(9,B2:B6)', '=SUBTOTAL(109,B2:B6)'],
    ['ink', 9, 'East'],
    ['bag', 4, 'East'],
    ['clip', 9, 'East'],
    ['paper', 5, 'West'],
  ]
const colours = (limit: number) =>
  ({
    edit: 'setConditionalFormats',
    range: 'Sheet1!A2:A6',
    rules: [{ when: 'formula', formula: '=$B2>=' + limit, look: { fill: '#991122', colour: '#FFCC44' } }],
  }) satisfies WorkbookEdit
const order = {
  edit: 'sort',
  range,
  by: [{ column: 'Product', fill: '#991122' }, { column: 'Region' }, { column: 'Price' }],
} satisfies WorkbookEdit
const paint = { edit: 'setFilter', range, columns: [{ column: 'Product', font: '#FFCC44' }] } satisfies WorkbookEdit
const clear = { ...paint, columns: null } satisfies WorkbookEdit
const hide = { edit: 'setHidden', rows: 'Sheet1!3:3', hidden: true } satisfies WorkbookEdit
async function compare(surface: 'sdk' | 'http' | 'mcp', connect: (origin: string) => Connect) {
  const types = await joinedTypes(new URL('../../../draw/fonts/', import.meta.url))
  const place = await makePlace()
  let office = openOffice(place, { types })
  try {
    const { port } = await office.listen({ port: 0 })
    const origin = 'http://127.0.0.1:' + port
    const client = connect(origin)
    const team = await company(office, 'acme')
    const editor = await joins(office, team, 'clara', 'editor')
    const writer = await agentOf(editor)
    const sdk = client(writer)

    const id = await sheetWith(team.boss, 'Sort and filter', values, team.shared)
    await team.boss.edit(id, [colours(9), { edit: 'setNote', cell: 'Sheet1!A3', text: 'Ink only' }])
    const observations: Observation[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual, operation).toEqual(expected)
      observations.push({ surface, operation, expected, actual })
    }
    const refusal = (operation: string, expected: string, result: unknown) => {
      if (!isRefusal(result)) throw Error(operation + ' was accepted')
      record(operation, expected, result.refused)
    }

    const ask = { id, what: 'outline' } as const
    const detail = (name: string) => ({ id, what: 'capabilities', place: 'spreadsheet.' + name }) as const
    for (const name of ['sort', 'setFilter', 'setHidden']) {
      const command = good(await sdk.act('fetch', detail(name))).operations?.[0]
      record(
        'find ' + name,
        ['spreadsheet.' + name, 'editor', 'allowed', 'edit', 1],
        [command?.id, command?.role, command?.permission, command?.action, command?.version],
      )
      if (name !== 'setHidden')
        record(name + ' explains rendered styles', true, command?.does.includes('displayed fill'))
    }
    const before = good(await sdk.act('fetch', ask))
    const basis = (changeId: string, read: typeof before) => ({
      id,
      baseRevision: read.revision,
      request: read.request,
      seen: [read.seen],
      changeId,
    })
    const pending = good(sdk.prepare('edit', { ...basis(writer.changeId(), before), edits: [order] }))
    const first = good(await pending.send())
    const retry = good(await pending.send())
    record(
      'acknowledge once on retry',
      [2, 3, 3, true],
      [before.revision, first.revision, retry.revision, retry.change === idIn(first, 'change')],
    )
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office))
    const connected = client(back)

    const products = async (reader = connected) =>
      good(await reader.act('fetch', { id, what: 'content', place: 'Sheet1!A2:A6' })).cells?.map((row) => row[0]?.value)
    const totals = async (reader = connected) =>
      good(await reader.act('fetch', { id, what: 'content', place: 'Sheet1!D2:E2' })).cells?.[0]?.map(
        (cell) => cell.value,
      )
    const sorted = ['ink', 'clip', 'bag', 'pen', 'paper']
    record('restart and retain stable ties', sorted, await products())
    record(
      'the note follows its record',
      'Ink only',
      good(await connected.act('fetch', { id, what: 'object', place: 'Sheet1!A2' })).objects?.[0]?.cell?.note,
    )
    const undo = async (change: string) =>
      good(await connected.act('undo', { of: [change], changeId: back.changeId() }))
    const original = await undo(idIn(first, 'change'))
    record('undo sorting', ['pen', 'ink', 'bag', 'clip', 'paper'], await products())
    await undo(idIn(original, 'change'))
    record('redo sorting', sorted, await products())
    const send = async (edits: readonly WorkbookEdit[]) => {
      const read = good(await connected.act('fetch', ask))
      return connected.act('edit', { ...basis(back.changeId(), read), edits: [...edits] })
    }
    const beforeFilter = good(await connected.act('fetch', ask))
    const prepared = good(connected.prepare('edit', { ...basis(back.changeId(), beforeFilter), edits: [hide, paint] }))
    const masked = good(await prepared.send())
    record('filter retry', true, masked.change === good(await prepared.send()).change)
    record('count a hidden but matching price only in the first subtotal', [18, 9], await totals())
    const refresh = good(await send([colours(5)]))
    record('include the newly matching west price', [23, 14], await totals())
    const reverse = await undo(idIn(refresh, 'change'))
    record('undo the new colour threshold', [18, 9], await totals())
    await undo(idIn(reverse, 'change'))
    record('redo the new colour threshold', [23, 14], await totals())
    const choices = {
      ...paint,
      columns: [
        { column: 'Region', values: ['East'] },
        { column: 'Price', conditions: [{ is: 'greaterThan', value: 5 }] },
      ],
    } satisfies WorkbookEdit
    good(await send([choices]))
    record('list and condition intersect', [18, 9], await totals())
    good(await send([clear]))
    record('manual row remains hidden', [29, 20], await totals())
    const visible = async (reader: OfficeActionClient) =>
      good(
        await reader.act('fetch', {
          id,
          what: 'object',
          place: range,
          filterView: { name: 'Priority', columns: paint.columns },
        }),
      ).objects?.map((row) => row.place)
    record('private font mask', ['Sheet1!2:2', 'Sheet1!6:6'], await visible(connected))
    for (const role of ['viewer', 'commenter']) {
      const who = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const limited = client(who)
      record(role + ' reads without changing the shared mask', ['Sheet1!2:2', 'Sheet1!6:6'], await visible(limited))
      for (const edit of [order, paint, hide]) {
        const read = good(await limited.act('fetch', ask))
        refusal(
          role + ' cannot ' + edit.edit,
          'not_allowed',
          await limited.act('edit', { ...basis(who.changeId(), read), edits: [edit] }),
        )
      }
    }
    const outsider = client(await agentOf((await company(office, 'other')).boss))
    refusal('other workspace', 'not_found', await outsider.act('fetch', detail('sort')))
    refusal(
      'invalid colour pair',
      'invalid',
      await send([{ ...order, by: [{ column: 'Price', fill: '#FFFFFF', font: '#333333' }] }]),
    )
    refusal('invalid row target', 'invalid', await send([{ ...hide, columns: 'Sheet1!A:B' }]))
    refusal(
      'invalid filter rolls back preceding edits',
      'invalid',
      await send([
        paint,
        { ...hide, hidden: false },
        { ...order, by: [{ column: 'Price' }] },
        { ...paint, columns: [{ column: 'Absent', values: [1] }] },
      ]),
    )
    record('rollback restores products', sorted, await products())
    record('rollback restores manual and filtered states', [29, 20], await totals())
    const stale = good(await connected.act('fetch', ask))
    await team.boss.on(office).edit(id, [{ edit: 'setCells', at: 'Sheet1!Z1', values: [[19]] }])
    refusal(
      'stale exact filter',
      'changed_since',
      await connected.act('edit', { ...basis(back.changeId(), stale), edits: [clear], exactRevision: true }),
    )

    good(await send([{ edit: 'protectSheet', sheet: 'Sheet1', on: true }]))
    for (const edit of [order, paint, hide]) refusal('protected ' + edit.edit, 'not_allowed', await send([edit]))
    record('locked totals still distinguish manual hiding', [29, 20], await totals())
    process.stdout.write('ORDER_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('S12 S13 S08 compares displayed row order and overlapping visibility through the installed client [cap:SH-19] [cap:SH-20] [cap:SH-21] [cap:SH-23] [cap:CMD-SPREADSHEET-SET-FILTER] [cap:CMD-SPREADSHEET-SET-HIDDEN] [cap:CMD-SPREADSHEET-SORT]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(37)
  })
}, 120_000)
it('S12 S13 S08 compares sorting, masking, retry and manual visibility over HTTP and MCP [cap:SH-19] [cap:SH-20] [cap:SH-21] [cap:SH-23] [cap:CMD-SPREADSHEET-SET-FILTER] [cap:CMD-SPREADSHEET-SET-HIDDEN] [cap:CMD-SPREADSHEET-SORT]', async () => {
  const http = await compare(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await compare(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(http).toEqual(mcp)
}, 120_000)
