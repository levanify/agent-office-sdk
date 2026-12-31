import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, good, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
const checked = Schema.Struct({ rangeAccess: Schema.optional(Schema.Literals(['allowed', 'denied'])) })
const grant = (range: string, grants: readonly string[]) => ({ edit: 'rangePolicy', range: 'Sheet1!' + range, grants })
async function exercise(surface: 'sdk' | 'http' | 'mcp', access: (origin: string) => Connect) {
  const files = await openFiles()
  try {
    const { boss, mia, acme, origin, office } = files
    const id = await sheetWith(boss, 'Cells', [[1, 2, 3]], acme.shared)
    const commenter = await joins(office, acme, 'reader', 'commenter')
    const people = [
      good(await office.settings.me(mia.key)).person.id,
      good(await office.settings.me(commenter.key)).person.id,
    ]
    await boss.edit(id, [grant('B1:D1', people), grant('C1', [])])
    const connect = access(origin),
      actor = await agentOf(mia),
      writer = connect(actor)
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
    const inspect = async (client: OfficeActionClient, what: 'content' | 'object') => {
      const reply = good(await client.act('fetch', { what, id, place: 'Sheet1!A1:D1' }))
      for (const person of people) expect(JSON.stringify(reply)).not.toContain(person)
      expect(JSON.stringify(reply)).not.toContain('grants')
      const cells = what === 'content' ? reply.cells?.[0] : reply.objects?.map(({ cell }) => cell)
      return cells?.map((cell) => Schema.decodeUnknownSync(checked)(cell).rangeAccess ?? null)
    }
    const permitted = [null, 'allowed', 'denied', 'allowed']
    const denied = [null, 'denied', 'denied', 'denied']
    check('overlapping rules on values and a blank', permitted, await inspect(writer, 'content'))
    check('inspect cells without disclosing recipients', permitted, await inspect(writer, 'object'))
    check('read-only agent of permitted editor', denied, await inspect(connect(await agentOf(mia, true)), 'content'))
    check('commenter named in the rule', denied, await inspect(connect(await agentOf(commenter)), 'object'))
    check('agent of unlisted owner', denied, await inspect(connect(await agentOf(boss)), 'content'))
    const write = async (at: string) => {
      const read = good(await writer.act('fetch', { id, what: 'content', place: at }))
      const result = await writer.act('edit', {
        id,
        baseRevision: read.revision,
        request: read.request,
        seen: [read.seen],
        changeId: actor.changeId(),
        edits: [{ edit: 'setCells', at, values: [[8]] }],
      })
      return isRefusal(result) ? result.refused : result.status
    }
    check('write the allowed cell', 'done', await write('Sheet1!B1'))
    check('refuse at the intersection', 'not_allowed', await write('Sheet1!C1'))
    const unlock = { edit: 'protectSheet', sheet: 'Sheet1', on: true, editable: 'Sheet1!D1' }
    expect(await boss.tryEdit(id, [unlock])).toHaveProperty('refused', 'not_allowed')
    await mia.edit(id, [unlock])
    check('sheet lock still applies', [null, 'denied', 'denied', 'allowed'], await inspect(writer, 'object'))
    check('refuse after locking the cell', 'not_allowed', await write('Sheet1!B1'))
    process.stdout.write('RANGE_ACCESS_RESULTS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('P10 S18 checks installed SDK cell access before and after an authorized unlock [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY] [cap:ACTION-FETCH]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(9)
}, 120000)
it('P10 S18 checks HTTP and MCP cell access before and after an authorized unlock [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY] [cap:ACTION-FETCH]', async () => {
  const http = await exercise(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await exercise(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120000)
