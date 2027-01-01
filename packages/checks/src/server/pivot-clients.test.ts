import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { joinedTypes } from '@office/server'
import { type WorkbookEdit } from '@office/sheet'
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
const at = 'Sheet1!G2'
const pivot = {
  edit: 'setPivot',
  at,
  source: 'Orders',
  rows: 'Team',
  columns: 'Quarter',
  values: 'Sales',
  aggregate: 'sum',
  filter: { field: 'Channel', members: ['Open'] },
} satisfies WorkbookEdit
const report = [
  ['sum of Sales', 'Quarter', null, null],
  ['Team', 'Q1', 'Q2', 'Grand Total'],
  ['North', 2, 8, 10],
  ['(blank)', 15, null, 15],
  ['Grand Total', 17, 8, 25],
]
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
    const id = await sheetWith(
      team.boss,
      'Orders',
      [
        ['Channel', 'Sales', 'Team', 'Quarter'],
        ['Open', 12, null, 'Q1'],
        ['Open', 3, null, 'Q1'],
        ['Open', 8, 'North', 'Q2'],
        ['Closed', 100, 'South', 'Q3'],
        ['Closed', 80, '(blank)', 'Q1'],
        ['Open', 2, 'North', 'Q1'],
      ],
      team.shared,
    )
    await team.boss.edit(id, [
      { edit: 'setCells', at: 'Sheet1!K2', values: [[91]] },
      { edit: 'setTable', range: 'Sheet1!A1:D7', name: 'Orders' },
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
    const ask = { id, what: 'outline' } as const
    const discover = good(await sdk.act('fetch', detail))
    const command = discover.operations?.[0]
    if (command === undefined || discover.operations?.length !== 1) throw Error('Expected one pivot command')
    const schema = Schema.decodeUnknownSync(
      Schema.Struct({
        required: Schema.Array(Schema.String),
        properties: Schema.Record(Schema.String, Schema.Unknown),
      }),
    )(command.schema)
    const axes = ['source', 'rows', 'columns', 'values', 'aggregate', 'filter']
    record(
      'discover grouped sum with filters',
      ['spreadsheet.setPivot', 'edit', 1, 'editor', 'allowed', ['at'], axes],
      [
        command.id,
        command.action,
        command.version,
        command.role,
        command.permission,
        schema.required,
        axes.filter((key) => key in schema.properties),
      ],
    )
    const before = good(await sdk.act('fetch', ask))
    const basis = (changeId: string, read: typeof before) => ({
      id,
      baseRevision: read.revision,
      request: read.request,
      seen: [read.seen],
      changeId,
    })
    const pending = good(sdk.prepare('edit', { ...basis(writer.changeId(), before), edits: [pivot] }))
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
    const outline = good(await connected.act('fetch', ask))
    record(
      'inspect persisted definition',
      [3, 'Pivot · current · Orders · Channel in ["Open"] · sum of Sales by Team and Quarter'],
      [outline.revision, outline.outline?.find((item) => item.place === at && item.title.startsWith('Pivot'))?.title],
    )
    const inspect = async (operation: string, revision: number, expected: unknown) => {
      const read = good(await connected.act('fetch', { id, what: 'content', place: 'Sheet1!G2:J6' }))
      record(
        operation,
        [revision, expected],
        [read.revision, read.cells?.map((line) => line.map((item) => item.value ?? null))],
      )
      return read
    }
    await inspect('reopen filtered pivot after restart', 3, report)
    const members = good(await connected.act('fetch', { id, what: 'trace', place: 'Sheet1!H5' }))
    record(
      'inspect blank team contributions',
      ['Pivot · sum of Sales · 2 source rows', ['Sheet1!H5', 'Sheet1!B2', 'Sheet1!B3']],
      [members.sources?.[0]?.from, members.sources?.map((item) => item.place)],
    )
    for (const role of ['viewer', 'commenter']) {
      const restricted = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const limited = client(restricted)
      const capabilities = good(await limited.act('fetch', detail))
      const read = good(await limited.act('fetch', ask))
      record(role + ' write permission', 'denied', capabilities.operations?.[0]?.permission)
      refusal(
        role + ' removal',
        'not_allowed',
        await limited.act('edit', {
          ...basis(restricted.changeId(), read),
          edits: [{ edit: 'setPivot', at, remove: true }],
        }),
      )
    }
    const outsider = client(await agentOf((await company(office, 'other')).boss))
    refusal(
      'other organization trace',
      'not_found',
      await outsider.act('fetch', { id, what: 'trace', place: 'Sheet1!H5' }),
    )
    refusal('other organization discovery', 'not_found', await outsider.act('fetch', detail))
    const send = async (edits: readonly WorkbookEdit[]) => {
      const read = good(await connected.act('fetch', ask))
      return connected.act('edit', { ...basis(back.changeId(), read), edits: [...edits] })
    }
    refusal(
      'empty selection',
      'invalid',
      await send([{ edit: 'setPivot', at, filter: { field: 'Channel', members: [] } }]),
    )
    refusal('overwrite derived result', 'pivot', await send([{ edit: 'setCells', at: 'Sheet1!H5', values: [[99]] }]))
    refusal(
      'atomic refusal on filter expansion',
      'in_the_way',
      await send([
        { edit: 'setCells', at: 'Sheet1!K2', values: [[92]] },
        { edit: 'setPivot', at, filter: null },
      ]),
    )
    const neighbor = good(await connected.act('fetch', { id, what: 'content', place: 'Sheet1!K2' }))
    record('occupied neighbor intact', 91, neighbor.cells?.[0]?.[0]?.value)
    const stale = await inspect('no partial change', 3, report)
    await team.boss.on(office).edit(id, [{ edit: 'setCells', at: 'Sheet1!B3', values: [[9]] }])
    refusal(
      'reject stale replacement',
      'changed_since',
      await connected.act('edit', { ...basis(back.changeId(), stale), exactRevision: true, edits: [pivot] }),
    )
    const warning = good(await connected.act('fetch', { id, what: 'trace', place: 'Sheet1!H5' }))
    record(
      'withhold stale contributors',
      ['Refresh the pivot at Sheet1!G2 before tracing source rows'],
      warning.sources?.map((row) => row.from),
    )
    const refresh = good(await send([{ edit: 'setPivot', at }]))
    const updated = [...report.slice(0, 3), ['(blank)', 21, null, 21], ['Grand Total', 23, 8, 31]]
    await inspect('refresh after source edit', 5, updated)
    const undo = good(await connected.act('undo', { of: [idIn(refresh, 'change')], changeId: back.changeId() }))
    await inspect('undo refresh', 6, report)
    good(await connected.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await inspect('redo refresh', 7, updated)
    process.stdout.write('PIVOT_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('S11 T13 inspects a filtered pivot after restart and refreshes it with an installed client [cap:SH-49] [cap:CMD-SPREADSHEET-SET-PIVOT]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(21)
  })
}, 120_000)
it('S11 T16 compares filtered pivot discovery, drill, refresh and denied edits over HTTP and MCP [cap:SH-49] [cap:CMD-SPREADSHEET-SET-PIVOT]', async () => {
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
