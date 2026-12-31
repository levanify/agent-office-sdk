import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { joinedTypes } from '@office/server'
import type { WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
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
const at = 'Totals!A1'
const pivot = {
  edit: 'setPivot',
  at,
  source: 'Orders',
  rows: 'Team',
  columns: 'Date',
  values: 'Sales',
  columnDates: 'quarter',
  rowOrder: 'largest',
  aggregate: 'sum',
  filter: { field: 'Open', members: [true] },
} satisfies WorkbookEdit
const traceStep = Schema.Struct({
  place: Schema.String,
  pivotRow: Schema.optional(Schema.String.check(Schema.isMinLength(1))),
})
async function compare(surface: 'sdk' | 'http' | 'mcp', connect: (origin: string) => Connect) {
  const types = await joinedTypes(new URL('../../../draw/fonts/', import.meta.url))
  const place = await makePlace()
  const office = openOffice(place, { types })
  try {
    const { port } = await office.listen({ port: 0 })
    const client = connect('http://127.0.0.1:' + port)
    const team = await company(office, 'acme')
    const writer = await agentOf(await joins(office, team, 'clara', 'editor'))
    const sdk = client(writer)
    const id = await sheetWith(
      team.boss,
      'Orders',
      [
        ['Team', 'Date', 'Sales', 'Open', 'Cost'],
        ['A', 45292, 5, true, null],
        ['Z', 45383, 7, true, null],
        ['Z', 45412, '=E4', true, 9],
        ['Z', 45412, 88, false, null],
      ],
      team.shared,
    )
    await team.boss.edit(id, [
      { edit: 'setTable', range: 'Sheet1!A1:E5', name: 'Orders' },
      { edit: 'addSheet', name: 'Totals' },
      { edit: 'setNote', cell: 'Sheet1!C3', text: 'Confidential' },
    ])
    const observations: Observation[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual, operation).toEqual(expected)
      observations.push({ surface, operation, expected, actual })
    }
    const refusal = (operation: string, expected: string, result: unknown) => {
      if (!isRefusal(result)) throw Error(operation + ' was accepted')
      record(operation, expected, result.refused)
    }
    const detail = { id, what: 'capabilities', place: 'spreadsheet.setPivot' } as const
    const command = good(await sdk.act('fetch', detail)).operations?.[0]
    const fields = Schema.decodeUnknownSync(
      Schema.Struct({ properties: Schema.Record(Schema.String, Schema.Unknown) }),
    )(command?.schema)
    record(
      'discover grouping and sort',
      ['allowed', true, true],
      [command?.permission, 'columnDates' in fields.properties, 'rowOrder' in fields.properties],
    )
    const edit = async (change: WorkbookEdit) => {
      const read = good(await sdk.act('fetch', { id, what: 'outline' }))
      return good(
        sdk.prepare('edit', {
          id,
          baseRevision: read.revision,
          request: read.request,
          seen: [read.seen],
          changeId: writer.changeId(),
          edits: [change],
        }),
      )
    }
    const create = await edit(pivot)
    const first = good(await create.send()),
      retry = good(await create.send())
    record(
      'create grouped quarters once',
      [3, 3, true],
      [first.revision, retry.revision, first.change === retry.change],
    )
    const grid = async () =>
      good(await sdk.act('fetch', { id, what: 'content', place: 'Totals!A2:D4' })).cells?.map((line) =>
        line.map((cell) => cell.value ?? null),
      )
    const header = ['Team', '2024 Q1', '2024 Q2', 'Grand Total']
    const zed = ['Z', null, 16, 16]
    record('largest filtered subtotal first', [header, zed, ['A', 5, null, 5]], await grid())
    const trace = (place: string) => ({ id, what: 'trace', place }) as const
    const start = { ...trace('Totals!C3'), limit: 1 }
    const root = good(await sdk.act('fetch', start))
    const page = async (after: string | undefined) =>
      good(
        await sdk.act('fetch', {
          ...start,
          after: Schema.decodeUnknownSync(Schema.String.check(Schema.isMinLength(1)))(after),
        }),
      )
    const a = await page(root.next)
    const b = await page(a.next)
    const c = await page(b.next)
    const lines = [root, a, b, c].map((line) => Schema.decodeUnknownSync(Schema.Tuple([traceStep]))(line.sources)[0])
    record(
      'one step per page',
      ['Totals!C3', 'Sheet1!C3', 'Sheet1!C4', 'Sheet1!E4'],
      lines.map((line) => line.place),
    )
    record(
      'row identity only on direct contributors',
      [false, true, true, false],
      lines.map((line) => line.pivotRow !== undefined),
    )
    const ids = Schema.decodeUnknownSync(
      Schema.Array(Schema.String.check(Schema.isMinLength(1))).check(Schema.isBetweenLength(2, 2)),
    )(lines.slice(1, 3).map((line) => line.pivotRow))
    record('two unique rows', 2, new Set(ids).size)
    const readRows = async () =>
      Promise.all(
        ids.map(async (place) =>
          good(await sdk.act('fetch', { id, what: 'content', place, limit: 5 })).cells?.[0]?.map(
            (cell) => cell.value ?? null,
          ),
        ),
      )
    const input = [
      ['Z', 45383, 7, true, null],
      ['Z', 45412, 9, true, 9],
    ]
    record('resolve whole row identifiers', input, await readRows())
    const members = async (who: OfficeActionClient, place: string) =>
      Schema.decodeUnknownSync(Schema.Array(traceStep))(good(await who.act('fetch', trace(place))).sources)
    const viewer = client(await agentOf(await joins(office, team, 'reader', 'viewer')))
    const reply = good(await viewer.act('fetch', trace('Totals!C3')))
    record(
      'viewer sees only included source addresses and no note',
      [['Totals!C3', 'Sheet1!C3', 'Sheet1!C4', 'Sheet1!E4'], false],
      [reply.sources?.map((line) => line.place), JSON.stringify(reply).includes('Confidential')],
    )
    refusal(
      'viewer cannot reuse the editor cursor',
      'changed_since',
      await viewer.act('fetch', { ...start, after: Schema.decodeUnknownSync(Schema.String)(root.next) }),
    )
    const stranger = client(await agentOf((await company(office, 'other')).boss))
    refusal('different organization cannot drill', 'not_found', await stranger.act('fetch', start))
    refusal(
      'different organization cannot resolve row',
      'not_found',
      await stranger.act('fetch', { id, what: 'content', place: Schema.decodeUnknownSync(Schema.String)(ids[0]) }),
    )
    await team.boss.edit(id, [{ edit: 'insertRows', before: 'Sheet1!3', values: [['A', 45292, 20, true]] }])
    refusal(
      'stale continuation',
      'changed_since',
      await sdk.act('fetch', { ...start, after: Schema.decodeUnknownSync(Schema.String)(a.next) }),
    )
    record('stale report withholds contributors', [{ place: 'Totals!C3' }], await members(sdk, 'Totals!C3'))
    const update = good(await (await edit({ edit: 'setPivot', at })).send())
    const expected = [header, ['A', 25, null, 25], zed]
    record('refresh changes order', expected, await grid())
    const later = await members(sdk, 'Totals!C4')
    record(
      'follow contributors after insertion',
      ['Sheet1!C4', 'Sheet1!C5'],
      later.filter((line) => line.pivotRow !== undefined).map((line) => line.place),
    )
    record(
      'same ids after move',
      true,
      JSON.stringify(later.flatMap((step) => step.pivotRow ?? [])) === JSON.stringify(ids),
    )
    record('prior ids still resolve', input, await readRows())
    const undo = good(await sdk.act('undo', { of: [idIn(update, 'change')], changeId: writer.changeId() }))
    record('undo regrouping', [header, zed, ['A', 5, null, 5]], await grid())
    good(await sdk.act('undo', { of: [idIn(undo, 'change')], changeId: writer.changeId() }))
    record('redo regrouping', expected, await grid())
    process.stdout.write('QUARTER_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('S11 L05 drills to persistent row identities after regrouping quarters with the installed client [cap:SH-50]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(19)
  })
}, 120_000)
it('S11 L05 checks sorted quarter contributors, paging and denied access over HTTP and MCP [cap:SH-50]', async () => {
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
