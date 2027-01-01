import { at, expression, pivot, report, values, type Scenario } from '../engines/pivot-profit.ts'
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
const selection = { edit: 'setPivot', at, expression } satisfies WorkbookEdit
const row = { ...selection, expression: { ...expression, scope: 'row' } } satisfies WorkbookEdit
const clear = { ...selection, expression: null } satisfies WorkbookEdit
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
    const id = await sheetWith(team.boss, 'Calculated', values, team.shared)
    await team.boss.edit(id, [pivot])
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
    const axes = ['source', 'rows', 'columns', 'values', 'aggregate', 'expression']
    record(
      'discover calculated measures',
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
    const pending = good(sdk.prepare('edit', { ...basis(writer.changeId(), before), edits: [selection] }))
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

    const inspect = async (operation: string, scenario: Scenario) => {
      const matrix = good(await connected.act('fetch', { id, what: 'content', place: 'Sheet1!G4:I6' })).cells?.map(
        (line) => line.map((cell) => cell.value),
      )
      record(operation, report(scenario), matrix)
    }
    await inspect('reopen group scope after restart', 'group')
    const definition = good(await connected.act('fetch', ask)).outline?.find((x) => x.place === at)?.title ?? ''
    record(
      'inspect calculation and dependencies',
      [true, true, true],
      [definition.includes('Margin (group)'), definition.includes('[Sales]'), definition.includes('[Cost]')],
    )
    const drill = good(await connected.act('fetch', { id, what: 'trace', place: 'Sheet1!G5' })).sources?.map(
      (source) => source.place,
    )
    record(
      'trace both fields for duplicate rows',
      ['Sheet1!G5', 'Sheet1!C4', 'Sheet1!D4', 'Sheet1!C5', 'Sheet1!D5'],
      drill,
    )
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
      await outsider.act('fetch', { id, what: 'trace', place: 'Sheet1!G5' }),
    )
    refusal('other organization discovery', 'not_found', await outsider.act('fetch', detail))
    const send = async (edits: readonly WorkbookEdit[]) => {
      const read = good(await connected.act('fetch', ask))
      return connected.act('edit', { ...basis(back.changeId(), read), edits: [...edits] })
    }

    refusal(
      'circular formula',
      'invalid',
      await send([{ ...selection, expression: { ...expression, formula: '[Margin]+1' } }]),
    )
    refusal(
      'source name shadowed',
      'invalid',
      await send([{ ...selection, expression: { ...expression, name: 'Sales' } }]),
    )
    refusal(
      'missing dependency',
      'invalid',
      await send([{ ...selection, expression: { ...expression, formula: '[Unknown]+1' } }]),
    )
    refusal(
      'unknown arithmetic',
      'invalid',
      await send([{ ...selection, expression: { ...expression, formula: '[Sales]^2' } }]),
    )
    refusal('wrong total semantics', 'invalid', await send([{ ...selection, showAs: 'runningTotal' }]))
    refusal(
      'second edit rolls back valid measure',
      'invalid',
      await send([row, { ...selection, expression: { ...expression, formula: '42' } }]),
    )
    await inspect('group remains after failed batch', 'group')
    const stale = good(await connected.act('fetch', ask))
    await team.boss.on(office).edit(id, [{ edit: 'setCells', at: 'Sheet1!Z1', values: [[19]] }])
    refusal(
      'stale exact clear',
      'changed_since',
      await connected.act('edit', { ...basis(back.changeId(), stale), edits: [clear], exactRevision: true }),
    )
    const release = good(await send([row]))
    await inspect('calculate per source before summation', 'row')
    const undo = good(await connected.act('undo', { of: [idIn(release, 'change')], changeId: back.changeId() }))
    await inspect('undo scope', 'group')
    good(await connected.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await inspect('redo scope', 'row')
    good(await send([{ ...selection, expression: { ...expression, formula: '[Sales]-[Cost]' } }]))
    await inspect('changed formula rebuilds every subtotal', 'amount')
    good(await send([clear]))
    await inspect('clear measure', 'plain')
    const peer = good(await connected.act('fetch', { id, what: 'content', place: 'Sheet1!Z1' }))
    record('peer cell survives undo and calculation', 19, peer.cells?.[0]?.[0]?.value)
    process.stdout.write('DERIVED_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('S11 T13 compares a fresh profit matrix after measure edits through the installed client [cap:SH-54] [cap:CMD-SPREADSHEET-SET-PIVOT]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(25)
  })
}, 120_000)
it('S11 T16 compares measure discovery, drill, rollback and all subtotals over HTTP and MCP [cap:SH-54] [cap:CMD-SPREADSHEET-SET-PIVOT]', async () => {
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
