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
const grid = {
  edit: 'setSensitivityTable',
  range: 'Sheet1!C1:E3',
  rowInput: 'Sheet1!A2',
  columnInput: 'Sheet1!A1',
} satisfies WorkbookEdit
const capture = {
  edit: 'setScenario',
  action: 'capture',
  sheet: 'Sheet1',
  name: 'Base',
  inputs: ['Sheet1!A1', 'Sheet1!A2'],
} satisfies WorkbookEdit
const restore = { edit: 'setScenario', action: 'restore', sheet: 'Sheet1', name: 'Base' } satisfies WorkbookEdit
const base = [[12], [3], [37]],
  growth = [[22], [5], [111]]
const expected = [100, 200].map((price) => [1, 2].map((units) => price * units + 1))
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
      'Prices',
      [
        [12, null, '=A3', 1, 2],
        [3, null, 100],
        ['=A1*A2+1', null, 200],
      ],
      team.shared,
    )
    const observations: Observation[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual).toEqual(expected)
      observations.push({ surface, operation, expected, actual })
    }
    const refusal = (operation: string, expected: string, result: unknown) => {
      if (!isRefusal(result)) throw Error(operation + ' was accepted')
      record(operation, expected, result.refused)
    }
    const detail = (edit: string) => ({ id, what: 'capabilities', place: 'spreadsheet.' + edit }) as const
    for (const change of [grid, capture]) {
      const command = good(await sdk.act('fetch', detail(change.edit))).operations?.[0]
      const fields = Schema.decodeUnknownSync(
        Schema.Struct({ properties: Schema.Record(Schema.String, Schema.Unknown) }),
      )(command?.schema)
      const keys = Object.keys(change)
        .filter((key) => key !== 'edit')
        .toSorted()
      record(
        'discover ' + change.edit,
        ['spreadsheet.' + change.edit, 'editor', 'allowed', keys],
        [command?.id, command?.role, command?.permission, keys.filter((k) => k in fields.properties)],
      )
    }
    const outline = { id, what: 'outline' } as const
    const basis = async (who: Caller, connection: OfficeActionClient) => {
      const read = good(await connection.act('fetch', outline))
      return { id, baseRevision: read.revision, request: read.request, seen: [read.seen], changeId: who.changeId() }
    }
    const proposal = good(sdk.prepare('edit', { ...(await basis(writer, sdk)), edits: [grid, capture] }))
    const first = good(await proposal.send()),
      retry = good(await proposal.send())
    record(
      'persist grid and named case once',
      [2, 2, true],
      [first.revision, retry.revision, retry.change === first.change],
    )
    const read = async (connection: OfficeActionClient, place: string) =>
      good(await connection.act('fetch', { id, what: 'content', place })).cells?.map((line) =>
        line.map((c) => c.value ?? null),
      )
    const inspect = async (
      connection: OfficeActionClient,
      operation: string,
      model: readonly (readonly number[])[],
    ) => {
      record(
        operation,
        [model, expected],
        [await read(connection, 'Sheet1!A1:A3'), await read(connection, 'Sheet1!D2:E3')],
      )
    }
    await inspect(sdk, 'two inputs match direct calculation without mutation', base)
    await team.boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[22], [5]] }])
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office))
    const live = client(back)
    await inspect(live, 'changed model and preserved grid after restart', growth)
    const cases = async (who: OfficeActionClient) =>
      good(await who.act('fetch', outline))
        .outline?.filter((item) => item.title.startsWith('Scenario'))
        .map((item) => [item.place, item.title])
    record(
      'saved inputs and current values',
      [
        ['Sheet1!A1', 'Scenario · Base · changed · saved 12 · now 22'],
        ['Sheet1!A2', 'Scenario · Base · changed · saved 3 · now 5'],
      ],
      await cases(live),
    )
    const outsider = client(await agentOf((await company(office, 'outside')).boss))
    refusal('another organization cannot read saved inputs', 'not_found', await outsider.act('fetch', outline))
    const send = async (...edits: WorkbookEdit[]) => live.act('edit', { ...(await basis(back, live)), edits })
    refusal('occupied grid for editor', 'would_cover', await send(grid))
    refusal('duplicate name', 'invalid', await send({ ...capture, name: 'base' }))
    refusal(
      'cannot save a formula as an input',
      'invalid',
      await send({ ...capture, name: 'Other', inputs: ['Sheet1!A3'] }),
    )
    refusal(
      'duplicate input cells',
      'invalid',
      await send({ ...capture, name: 'Other', inputs: ['Sheet1!A1', 'Sheet1!A1'] }),
    )
    refusal('invalid input inside grid', 'invalid', await send({ ...grid, table: 'Sheet1!D2', rowInput: 'Sheet1!D3' }))
    refusal(
      'refused grid change rolls back restore',
      'invalid',
      await send(restore, { ...grid, table: 'Sheet1!D2', rowInput: 'Sheet1!D3' }),
    )
    await inspect(live, 'all refused requests leave both values and grid intact', growth)
    const stale = await basis(back, live)
    await team.boss.on(office).edit(id, [{ edit: 'setCells', at: 'Sheet1!G1', values: [[17]] }])
    refusal(
      'stale restore',
      'changed_since',
      await live.act('edit', { ...stale, exactRevision: true, edits: [restore] }),
    )
    const restored = good(await send(restore))
    await inspect(live, 'restore saved inputs and recalculate the model', base)
    const undo = good(await live.act('undo', { of: [idIn(restored, 'change')], changeId: back.changeId() }))
    await inspect(live, 'undo scenario restoration', growth)
    good(await live.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await inspect(live, 'redo restoration', base)
    const removed = good(
      await send(
        { ...restore, action: 'remove' },
        { edit: 'setSensitivityTable', table: 'Sheet1!E3', remove: true, keepNumbers: true },
      ),
    )
    record(
      'remove both and retain displayed values',
      [[], expected],
      [await cases(live), await read(live, 'Sheet1!D2:E3')],
    )
    good(await live.act('undo', { of: [idIn(removed, 'change')], changeId: back.changeId() }))
    record('undo joint removal', 2, (await cases(live))?.length)
    good(await send({ edit: 'setCells', at: 'Sheet1!D1', values: [[3]] }))
    record(
      'grid remains live after undo',
      [
        [301, 201],
        [601, 401],
      ],
      await read(live, 'Sheet1!D2:E3'),
    )
    for (const role of ['viewer', 'commenter']) {
      const member = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const other = client(member)
      record(role + ' sees no saved case', [], await cases(other))
      for (const change of [restore, grid]) {
        const command = good(await other.act('fetch', detail(change.edit))).operations?.[0]
        record(role + ' discovery ' + change.edit, 'denied', command?.permission)
        refusal(
          role + ' refusal ' + change.edit,
          'not_allowed',
          await other.act('edit', { ...(await basis(member, other)), edits: [change] }),
        )
      }
    }
    record(
      'restricted attempts preserve the updated grid',
      [
        [301, 201],
        [601, 401],
      ],
      await read(live, 'Sheet1!D2:E3'),
    )
    process.stdout.write('SCENARIO_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('S15 S21 compares a two-variable grid and restores a saved case with the installed client [cap:SH-62] [cap:CMD-SPREADSHEET-SET-SCENARIO] [cap:CMD-SPREADSHEET-SET-SENSITIVITY-TABLE]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(32)
  })
}, 120_000)
it('S15 S21 checks grid and case permissions, restart, restore, rollback and undo over HTTP and MCP [cap:SH-62] [cap:CMD-SPREADSHEET-SET-SCENARIO] [cap:CMD-SPREADSHEET-SET-SENSITIVITY-TABLE]', async () => {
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
