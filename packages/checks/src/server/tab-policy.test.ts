import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import type { WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Transport = 'sdk' | 'http' | 'mcp'
type Connect = (who: Caller) => OfficeActionClient
const policy = { edit: 'protectWorkbook', on: true, allowed: ['copy', 'delete'] } satisfies WorkbookEdit
const copy = { edit: 'copySheet', sheet: 'Sheet1', name: 'Review' } satisfies WorkbookEdit
const actionList = Schema.Array(Schema.String).check(Schema.isBetweenLength(6, 6))
const schema = Schema.Struct({
  properties: Schema.Struct({
    on: Schema.Struct({ type: Schema.Literal('boolean') }),
    allowed: Schema.Struct({ items: Schema.Struct({ enum: actionList }) }),
  }),
})

async function compare(surface: Transport, clientAt: (origin: string) => Connect) {
  const files = await openFiles()
  try {
    const { office, acme, boss, mia, origin } = files
    const writer = await agentOf(mia)
    const viewer = await agentOf(await joins(office, acme, 'reader', 'viewer'))
    const stranger = await agentOf((await company(office, 'other')).boss)
    const connect = clientAt(origin)
    const observations: {
      readonly surface: Transport
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual, surface + ' ' + operation).toEqual(expected)
      observations.push({ surface, operation, expected, actual })
    }
    const id = await sheetWith(boss, 'Plan ' + surface, [[37]], acme.shared)
    const client = connect(writer)
    const detail = { id, what: 'capabilities', place: 'spreadsheet.protectWorkbook' } as const
    const ask = { id, what: 'object', place: 'Sheet1!A1' } as const
    const discover = good(await client.act('fetch', detail))
    expect(discover.operations).toMatchObject([
      {
        id: detail.place,
        role: 'editor',
        permission: 'allowed',
        action: 'edit',
        version: 1,
        example: { edit: 'protectWorkbook', on: true, allowed: ['move'] },
      },
    ])
    record(
      'inspect all six tab actions',
      ['add', 'copy', 'delete', 'move', 'rename', 'visibility'],
      Schema.decodeUnknownSync(schema)(discover.operations?.[0]?.schema).properties.allowed.items.enum.toSorted(),
    )
    const outsider = connect(stranger)
    for (const query of [ask, detail]) expect(await outsider.act('fetch', query)).toHaveProperty('refused', 'not_found')
    const restricted = connect(viewer)
    record('viewer permission', 'denied', good(await restricted.act('fetch', detail)).operations?.[0]?.permission)
    const read = good(await client.act('fetch', ask))
    const basis = (user: Caller, data: typeof read) => ({
      id,
      changeId: user.changeId(),
      baseRevision: data.revision,
      request: data.request,
      seen: [data.seen],
    })
    const limited = good(await restricted.act('fetch', ask))
    expect(await restricted.act('edit', { ...basis(viewer, limited), edits: [policy] })).toHaveProperty(
      'refused',
      'not_allowed',
    )
    const prepared = good(client.prepare('edit', { ...basis(writer, read), edits: [policy] }))
    const first = good(await prepared.send())
    expect(first.revision).toBe(2)
    const retry = good(await prepared.send())
    record('repeat the same policy request', [2, true], [retry.revision, retry.change === idIn(first, 'change')])
    const loaded = good(await client.act('fetch', ask))
    expect(loaded.objects).toMatchObject([
      { cell: { structure: { allowed: policy.allowed, managed: false }, value: 37 } },
    ])
    const applied = good(await client.act('edit', { ...basis(writer, loaded), edits: [copy] }))
    await boss.edit(id, [{ ...policy, allowed: ['copy', 'delete', 'rename'] }])
    const undo = good(await client.act('undo', { of: [idIn(applied, 'change')], changeId: writer.changeId() }))
    const stale = good(await client.act('fetch', ask))
    await boss.edit(id, [{ ...policy, allowed: ['add', 'delete'] }])
    expect(await client.act('edit', { ...basis(writer, stale), exactRevision: true, edits: [policy] })).toHaveProperty(
      'refused',
      'changed_since',
    )
    const redo = await client.act('undo', { of: [idIn(undo, 'change')], changeId: writer.changeId() })
    record('recheck policy before redoing the copy', 'not_allowed', isRefusal(redo) ? redo.refused : 'applied')
    expect(good(await client.act('fetch', ask))).toMatchObject({
      revision: 6,
      objects: [{ cell: { structure: { allowed: ['add', 'delete'] }, value: 37 } }],
    })
    process.stdout.write('TAB_POLICY_RESULTS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await files.close()
  }
}

it('S18 discovers workbook rules and rechecks copy authority after a concurrent change with the installed SDK [cap:SH-69]', async () => {
  const observed = await withInstalledClient(async (connect) => compare('sdk', () => connect))
  expect(observed).toHaveLength(4)
}, 120_000)

it('S18 discovers workbook rules and rechecks copy authority after a concurrent change over HTTP and MCP [cap:SH-69]', async () => {
  const http = await compare(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await compare(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120_000)
