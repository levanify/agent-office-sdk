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
const at = 'Sheet1!F2',
  target = 'Sheet1!L2',
  chart = 'Sheet1!Trend'
const pivot = {
  edit: 'setPivot',
  at,
  source: 'Sheet1!A1:D5',
  rows: 'Team',
  columns: 'Period',
  values: 'Sales',
} satisfies WorkbookEdit
const link = { edit: 'setPivot', at: target, filtersFrom: at, chart } satisfies WorkbookEdit
const selection = { edit: 'setPivot', at, filter: { field: 'Channel', members: ['Open'] } } satisfies WorkbookEdit
const clear = { ...selection, filter: null } satisfies WorkbookEdit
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
        ['Team', 'Period', 'Sales', 'Channel'],
        ['West', 'Q1', 8, 'Open'],
        ['West', 'Q2', 5, 'Open'],
        ['East', 'Q1', 7, 'Closed'],
        ['East', 'Q2', 9, 'Closed'],
      ],
      team.shared,
    )
    await team.boss.edit(id, [
      { ...pivot, aggregate: 'count' },
      { ...pivot, at: target },
      {
        edit: 'addChart',
        name: 'Trend',
        on: 'Sheet1!F10',
        kind: 'column',
        title: 'Sales',
        data: { range: 'Sheet1!L3:N5' },
      },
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
    const axes = ['source', 'rows', 'columns', 'values', 'aggregate', 'filtersFrom', 'filter', 'chart']
    record(
      'discover linked chart and filters',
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
    const pending = good(sdk.prepare('edit', { ...basis(writer.changeId(), before), edits: [link, selection] }))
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

    const inspect = async (operation: string, filtered: boolean) => {
      const row = filtered ? '5' : '6'
      const cell = async (address: string) =>
        good(await connected.act('fetch', { id, what: 'content', place: 'Sheet1!' + address })).cells?.[0]?.[0]?.value
      const drawing =
        good(await connected.act('fetch', { id, what: 'outline', place: chart })).outline?.[0]?.title ?? ''
      record(
        operation,
        [filtered ? 2 : 4, filtered ? 13 : 29, true, !filtered, false],
        [
          await cell('I' + row),
          await cell('O' + row),
          drawing.includes('West | 8 | 5'),
          drawing.includes('East | 7 | 9'),
          drawing.includes('Grand Total'),
        ],
      )
    }
    await inspect('restart keeps all three consumers', true)
    const definition = good(await connected.act('fetch', ask)).outline?.find((x) => x.place === target)?.title ?? ''
    record(
      'inspect persisted relationship',
      [true, true, true],
      [
        definition.includes('filters from ' + at),
        definition.includes('chart ' + chart),
        definition.includes('Channel in ["Open"]'),
      ],
    )
    const trace = async () =>
      good(await connected.act('fetch', { id, what: 'trace', place: 'Sheet1!O5' })).sources?.map((x) => x.place)
    record('drill selected source rows', ['Sheet1!O5', 'Sheet1!C2', 'Sheet1!C3'], await trace())
    for (const role of ['viewer', 'commenter']) {
      const restricted = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const limited = client(restricted)
      const capabilities = good(await limited.act('fetch', detail))
      const read = good(await limited.act('fetch', ask))
      record(role + ' write permission', 'denied', capabilities.operations?.[0]?.permission)
      refusal(
        role + ' clear',
        'not_allowed',
        await limited.act('edit', {
          ...basis(restricted.changeId(), read),
          edits: [clear],
        }),
      )
    }
    const outsider = client(await agentOf((await company(office, 'other')).boss))
    refusal(
      'other organization trace',
      'not_found',
      await outsider.act('fetch', { id, what: 'trace', place: 'Sheet1!O5' }),
    )
    refusal('other organization discovery', 'not_found', await outsider.act('fetch', detail))
    const send = async (edits: readonly WorkbookEdit[]) => {
      const read = good(await connected.act('fetch', ask))
      return connected.act('edit', { ...basis(back.changeId(), read), edits: [...edits] })
    }

    refusal('follower cannot override filters', 'invalid', await send([{ ...selection, at: target }]))
    refusal('no filter cycle', 'invalid', await send([{ ...link, at, filtersFrom: target }]))
    refusal('no self link', 'invalid', await send([{ ...link, filtersFrom: target }]))
    refusal('owner removal', 'in_the_way', await send([{ edit: 'setPivot', at, remove: true }]))
    refusal('another chart owner', 'invalid', await send([{ edit: 'setPivot', at, chart }]))
    refusal(
      'incompatible source',
      'invalid',
      await send([{ ...pivot, at: 'Sheet1!R2', source: 'Sheet1!A1:D4', filtersFrom: at }]),
    )
    refusal(
      'empty chart data',
      'invalid',
      await send([{ ...selection, filter: { field: 'Channel', members: ['Missing'] } }]),
    )
    refusal(
      'occupied follower rollback',
      'in_the_way',
      await send([{ edit: 'setCells', at: 'Sheet1!O6', values: [[200]] }, clear]),
    )
    await inspect('no partial chart or pivot change', true)
    const empty = good(await connected.act('fetch', { id, what: 'content', place: 'Sheet1!O6' }))
    record('undo previous cell in failed batch', null, empty.cells?.[0]?.[0]?.value ?? null)
    const stale = good(await connected.act('fetch', ask))
    await team.boss.on(office).edit(id, [{ edit: 'setCells', at: 'Sheet1!Z1', values: [[19]] }])
    refusal(
      'stale exact clear',
      'changed_since',
      await connected.act('edit', { ...basis(back.changeId(), stale), edits: [clear], exactRevision: true }),
    )
    const release = good(await send([clear]))
    await inspect('clearing restores both totals and chart categories', false)
    const undo = good(await connected.act('undo', { of: [idIn(release, 'change')], changeId: back.changeId() }))
    await inspect('undo shared change', true)
    good(await connected.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await inspect('redo shared change', false)
    good(await send([{ ...link, filtersFrom: null }, selection]))
    const detached = good(await connected.act('fetch', { id, what: 'content', place: 'Sheet1!O6' }))
    record('detached sum stays independent', 29, detached.cells?.[0]?.[0]?.value)
    const peer = good(await connected.act('fetch', { id, what: 'content', place: 'Sheet1!Z1' }))
    record('peer cell survives undo and detachment', 19, peer.cells?.[0]?.[0]?.value)
    process.stdout.write('SLICER_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('S11 T13 drives two reports and a linked chart through the installed client [cap:SH-52] [cap:CMD-SPREADSHEET-SET-PIVOT]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(27)
  })
}, 120_000)
it('S11 T16 compares shared filter discovery, drill, rollback, clear and detachment over HTTP and MCP [cap:SH-52] [cap:CMD-SPREADSHEET-SET-PIVOT]', async () => {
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
