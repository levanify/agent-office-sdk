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
const at = 'Sheet1!F2'
const pivot = {
  edit: 'setPivot',
  at,
  source: 'Sheet1!A1:D8',
  rows: 'Team',
  columns: 'Quarter',
  values: 'Sales',
  aggregate: 'sum',
  showAs: 'shareOfRow',
  filter: { field: 'Open', members: [true] },
} satisfies WorkbookEdit
const ranks = [
  [1, 1, 1],
  [1, 1, 1],
  [3, 3, 3],
  [null, null, null],
]
const running = [
  [4, 10, 10],
  [4, 10, 10],
  [2, 5, 5],
  [10, 25, 25],
]
const shares = [
  [0.4, 0.6, 1],
  [0.4, 0.6, 1],
  [0.4, 0.6, 1],
  [0.4, 0.6, 1],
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
        ['Team', 'Quarter', 'Sales', 'Open'],
        ['A', 'Q1', 4, true],
        ['A', 'Q2', 6, true],
        ['B', 'Q1', 4, true],
        ['B', 'Q2', 6, true],
        ['C', 'Q1', 2, true],
        ['C', 'Q2', 3, true],
        ['B', 'Q2', 100, false],
      ],
      team.shared,
    )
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
    const schema = Schema.decodeUnknownSync(
      Schema.Struct({ properties: Schema.Struct({ showAs: Schema.Struct({ enum: Schema.Array(Schema.String) }) }) }),
    )(command?.schema)
    record(
      'discover allowed measures',
      ['rank', 'runningTotal', 'shareOfColumn', 'shareOfRow', 'shareOfTotal', 'value'],
      schema.properties.showAs.enum.toSorted(),
    )
    const outline = { id, what: 'outline' } as const
    const basis = async (who: Caller, connection: OfficeActionClient) => {
      const read = good(await connection.act('fetch', outline))
      return { id, baseRevision: read.revision, request: read.request, seen: [read.seen], changeId: who.changeId() }
    }
    const first = good(sdk.prepare('edit', { ...(await basis(writer, sdk)), edits: [pivot] }))
    const made = good(await first.send()),
      retry = good(await first.send())
    record('create parent shares once', [2, 2, true], [made.revision, retry.revision, made.change === retry.change])
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office))
    const live = client(back)
    const grid = async (operation: string, revision: number, expected: unknown) => {
      const data = good(await live.act('fetch', { id, what: 'content', place: 'Sheet1!G4:I7' }))
      record(
        operation,
        [revision, expected],
        [data.revision, data.cells?.map((line) => line.map((cell) => cell.value ?? null))],
      )
    }
    const lineage = async (place: string) =>
      good(await live.act('fetch', { id, what: 'trace', place }))
        .sources?.slice(1)
        .map((line) => line.place)
    const change = async (edit: WorkbookEdit) => live.act('edit', { ...(await basis(back, live)), edits: [edit] })
    const measure = (showAs: 'rank' | 'runningTotal' | 'shareOfColumn' | 'shareOfTotal') =>
      ({ edit: 'setPivot', at, showAs }) as const
    await grid('reopen shares of filtered parent', 2, shares)
    record('parent denominator inputs', ['Sheet1!C2', 'Sheet1!C3'], await lineage('Sheet1!G4'))
    const viewer = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, 'reader', 'viewer'))
    const limited = client(viewer)
    refusal(
      'viewer cannot rank',
      'not_allowed',
      await limited.act('edit', { ...(await basis(viewer, limited)), edits: [measure('rank')] }),
    )
    const outsider = client(await agentOf((await company(office, 'other')).boss))
    refusal('other organization cannot inspect', 'not_found', await outsider.act('fetch', outline))
    const stale = await basis(back, live)
    good(await change(measure('runningTotal')))
    await grid('cumulative across visible quarters', 3, running)
    record('cumulative inputs', ['Sheet1!C4', 'Sheet1!C5'], await lineage('Sheet1!H5'))
    refusal(
      'stale measure choice',
      'changed_since',
      await live.act('edit', { ...stale, exactRevision: true, edits: [measure('rank')] }),
    )
    refusal('cannot accumulate averages', 'invalid', await change({ ...measure('runningTotal'), aggregate: 'average' }))
    await grid('failed requests leave cumulative values intact', 3, running)
    const ranked = good(await change(measure('rank')))
    await grid('filtered ties skip second place', 4, ranks)
    record('column rank comparison inputs', ['Sheet1!C2', 'Sheet1!C4', 'Sheet1!C6'], await lineage('Sheet1!G5'))
    record('no ranked grand total', [], await lineage('Sheet1!G7'))
    const undo = good(await live.act('undo', { of: [idIn(ranked, 'change')], changeId: back.changeId() }))
    await grid('undo rank change', 5, running)
    good(await live.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await grid('redo rank change', 6, ranks)
    good(await change(measure('shareOfColumn')))
    await grid('column parent shares', 7, [
      [0.4, 0.4, 0.4],
      [0.4, 0.4, 0.4],
      [0.2, 0.2, 0.2],
      [1, 1, 1],
    ])
    good(await change(measure('shareOfTotal')))
    await grid('grand total shares', 8, [
      [0.16, 0.24, 0.4],
      [0.16, 0.24, 0.4],
      [0.08, 0.12, 0.2],
      [0.4, 0.6, 1],
    ])
    process.stdout.write('MEASURE_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}

it('S11 L05 compares filtered measures, tied competition ranks and contributor scopes with an installed client [cap:SH-51]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(18)
  })
}, 120_000)
it('S11 L05 inspects and restores parent shares, running totals and ranks over HTTP and MCP [cap:SH-51]', async () => {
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
