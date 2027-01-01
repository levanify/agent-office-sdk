import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import type { WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
const sheet = 'Sheet1'
const input = { edit: 'setCells', at: 'Sheet1!A1', values: [[12]] } satisfies WorkbookEdit
const policy = {
  edit: 'protectSheet',
  sheet,
  on: true,
  editable: input.at,
  allowed: ['selectUnlockedCells', 'formatRows'],
} satisfies WorkbookEdit
const areas = Schema.Array(
  Schema.Struct({
    cell: Schema.Struct({
      value: Schema.Finite,
      protection: Schema.optional(Schema.Struct({ locked: Schema.Boolean, allowed: Schema.Array(Schema.String) })),
    }),
  }),
)
const actions = Schema.Struct({
  properties: Schema.Struct({
    allowed: Schema.Struct({ items: Schema.Struct({ enum: Schema.Array(Schema.String) }) }),
  }),
})
async function exercise(surface: 'sdk' | 'http' | 'mcp', create: (origin: string) => Connect) {
  const files = await openFiles()
  try {
    const { boss, acme, office, origin, mia } = files
    const connect = create(origin)
    const writer = await agentOf(mia)
    const active = connect(writer)
    const id = await sheetWith(boss, 'Forecast', [[1, 2]], acme.shared)
    const query = { id, what: 'object', place: 'Sheet1!A1:B1' } as const
    const details = { id, what: 'capabilities', place: 'spreadsheet.protectSheet' } as const
    const initial = good(await active.act('fetch', query))
    const ask = (who: Caller, read: typeof initial) => ({
      id,
      request: read.request,
      seen: [read.seen],
      baseRevision: read.revision,
      changeId: who.changeId(),
    })
    const inspect = async () => {
      const state = good(await active.act('fetch', query))
      return {
        revision: state.revision,
        cells: Schema.decodeUnknownSync(areas)(state.objects).map(({ cell }) => [
          cell.value,
          cell.protection?.locked ?? null,
          cell.protection?.allowed ?? null,
        ]),
      }
    }
    const refusal = (reply: unknown) => (isRefusal(reply) ? reply.refused : 'applied')
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    const check = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual, surface + ' ' + operation).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const [command] = good(await active.act('fetch', details)).operations ?? []
    check(
      'inspect worksheet permissions',
      [
        'selectLockedCells',
        'selectUnlockedCells',
        'formatCells',
        'formatColumns',
        'formatRows',
        'insertColumns',
        'insertRows',
        'insertHyperlinks',
        'deleteColumns',
        'deleteRows',
        'sort',
        'autoFilter',
        'pivotTables',
        'objects',
        'scenarios',
      ].toSorted(),
      Schema.decodeUnknownSync(actions)(command?.schema).properties.allowed.items.enum.toSorted(),
    )
    check(
      'discover the editor action',
      ['spreadsheet.protectSheet', 'editor', 'allowed'],
      [command?.id, command?.role, command?.permission],
    )
    const outsider = connect(await agentOf((await company(office, 'other')).boss))
    check('cross-organization inspection', 'not_found', refusal(await outsider.act('fetch', query)))
    const viewer = await agentOf(await joins(office, acme, 'reader', 'viewer'))
    const limited = connect(viewer)
    const visible = good(await limited.act('fetch', query))
    check(
      'viewer changing policy',
      'not_allowed',
      refusal(await limited.act('edit', { ...ask(viewer, visible), edits: [policy] })),
    )
    check(
      'duplicate worksheet permissions',
      'invalid',
      refusal(await active.act('edit', { ...ask(writer, initial), edits: [{ ...policy, allowed: ['sort', 'sort'] }] })),
    )
    const prepared = good(active.prepare('edit', { ...ask(writer, initial), edits: [policy] }))
    const first = good(await prepared.send())
    const retry = good(await prepared.send())
    check('retry the policy change', [2, true], [retry.revision, retry.change === idIn(first, 'change')])
    const protectedCells = [
      [1, false, policy.allowed],
      [2, true, policy.allowed],
    ]
    check('inspect one protected neighbor', { revision: 2, cells: protectedCells }, await inspect())
    const now = good(await active.act('fetch', query))
    check(
      'mixed protected input',
      'not_allowed',
      refusal(await active.act('edit', { ...ask(writer, now), edits: [input, { ...input, at: 'Sheet1!B1' }] })),
    )
    const removed = good(await active.act('undo', { of: [idIn(first, 'change')], changeId: writer.changeId() }))
    check(
      'undo the rules',
      {
        revision: 3,
        cells: [
          [1, null, null],
          [2, null, null],
        ],
      },
      await inspect(),
    )
    good(await active.act('undo', { of: [idIn(removed, 'change')], changeId: writer.changeId() }))
    check('redo the rules', { revision: 4, cells: protectedCells }, await inspect())
    const stale = good(await active.act('fetch', query))
    await boss.edit(id, [{ ...policy, allowed: ['formatColumns'] }])
    check(
      'concurrent policy change',
      'changed_since',
      refusal(await active.act('edit', { ...ask(writer, stale), exactRevision: true, edits: [policy] })),
    )
    check(
      'keep the latest policy',
      {
        revision: 5,
        cells: [
          [1, false, ['formatColumns']],
          [2, true, ['formatColumns']],
        ],
      },
      await inspect(),
    )
    process.stdout.write('SHEET_POLICY_RESULTS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('S18 inspects and revises worksheet permissions with the installed client [cap:SH-70] [cap:CMD-SPREADSHEET-PROTECT-SHEET]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(12)
}, 120_000)
it('S18 compares worksheet permissions with authorized agents over HTTP and MCP [cap:SH-70] [cap:CMD-SPREADSHEET-PROTECT-SHEET]', async () => {
  const http = await exercise(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await exercise(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120_000)
