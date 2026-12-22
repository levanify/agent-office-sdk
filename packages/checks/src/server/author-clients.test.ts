import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { joinedTypes } from '@office/server'
import { expect, it } from 'vitest'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, emailOf, good, joins, numberIn, openOffice, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
async function inspect(surface: 'sdk' | 'http' | 'mcp', access: (origin: string) => Connect) {
  const files = await openFiles()
  try {
    const { boss, mia, office, acme, origin } = files
    const actor = await agentOf(mia, true),
      connect = access(origin),
      viewer = connect(await agentOf(await joins(office, acme, 'viewer', 'viewer')))
    const who = connect(actor),
      foreign = connect(await agentOf((await company(office, 'outside')).boss))
    const id = await sheetWith(
      boss,
      'Plan',
      [
        ['Region', 'Sales'],
        ['West', 20],
        ['East', 10],
      ],
      acme.shared,
    )
    const first = numberIn(await boss.read(id))
    const second = numberIn(await mia.edit(id, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[40]] }]))
    await boss.edit(id, [{ edit: 'sort', range: 'Sheet1!A1:B3', by: [{ column: 'Region' }] }])
    await boss.edit(id, [{ edit: 'insertRows', before: 'Sheet1!2', count: 1 }])
    const top = numberIn(await boss.edit(id, [{ edit: 'renameSheet', sheet: 'Sheet1', name: 'Report' }]))
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    function check(operation: string, expected: unknown, actual: unknown) {
      expect(actual, surface + ' ' + operation).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const query = { id, what: 'history', place: 'Report!B4' } as const
    const read = good(await who.act('fetch', query))
    const summary = (result: typeof read) =>
      result.changes?.map((c) => [
        c.revision,
        c.by,
        c.cellChange?.place,
        c.cellChange?.before?.value ?? null,
        c.cellChange?.after.value,
      ])
    const initial = [first, 'boss', 'Sheet1!B2', null, 20],
      latter = [second, 'mia', 'Sheet1!B2', 20, 40]
    check('authors after movement', [latter, initial], summary(read))
    check('stable workbook revision', top, read.revision)
    const page = good(await who.act('fetch', { ...query, limit: 1 }))
    check('first page', [latter], summary(page))
    if (page.next === undefined || page.next === '') throw Error('Missing continuation')
    check('next page', [initial], summary(good(await who.act('fetch', { ...query, after: page.next }))))
    check('revision range', [latter], summary(good(await who.act('fetch', { ...query, since: first }))))
    const old = { ...query, revision: second, place: 'Sheet1!B2' }
    check('pinned earlier address', [latter, initial], summary(good(await who.act('fetch', old))))
    for (const [name, client, code] of [
      ['viewer', viewer, 'not_allowed'],
      ['other tenant', foreign, 'not_found'],
    ] as const) {
      const result = await client.act('fetch', query)
      check(name, code, isRefusal(result) ? result.refused : 'read')
    }
    const invalid = await who.act('fetch', { ...query, place: 'Report!B3:B4' })
    check('range rejected', 'invalid', isRefusal(invalid) ? invalid.refused : 'read')
    await boss.edit(id, [{ edit: 'setCells', at: 'Report!A1', values: [['Area']] }])
    const changed = await who.act('fetch', { ...query, after: page.next })
    check('stale page', 'changed_since', isRefusal(changed) ? changed.refused : 'read')
    check('independent change', [latter, initial], summary(good(await who.act('fetch', query))))
    const reopened = openOffice(files.place, {
      types: await joinedTypes(new URL('../../../draw/fonts/', import.meta.url)),
      origin,
      server: 'reopened',
    })
    try {
      const after = await actor.on(reopened).read(id, query)
      expect(after['changes']).toEqual(read.changes)
    } finally {
      await reopened.close()
    }
    const removal = await boss.do('share', { id: acme.shared, change: { kind: 'remove', from: emailOf(acme, 'mia') } })
    good(await boss.approve(removal))
    const revoked = await who.act('fetch', old)
    check('removed access', 'not_found', isRefusal(revoked) ? revoked.refused : 'read')
    process.stdout.write('AUTHOR_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('S12 P05 follows workbook cell authors and access using the installed SDK [cap:SH-68]', async () => {
  expect(await withInstalledClient(async (connect) => inspect('sdk', () => connect))).toHaveLength(12)
}, 120000)
it('S12 P05 compares workbook provenance across HTTP and MCP after moving rows and renaming the tab [cap:SH-68]', async () => {
  const http = await inspect(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await inspect(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120000)
