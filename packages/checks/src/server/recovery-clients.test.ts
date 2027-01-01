import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { joinedTypes } from '@office/server'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { cellsIn, given, openFiles, sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { askMcp, overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, numberIn, openOffice, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
async function recover(surface: 'sdk' | 'http' | 'mcp', access: (origin: string) => Connect) {
  const files = await openFiles()
  try {
    const { place, office, boss, mia, origin, acme } = files
    const connect = access(origin)
    const actor = await agentOf(mia)
    const writer = connect(actor)
    const guest = await agentOf(await joins(office, acme, 'guest', 'viewer')),
      viewer = connect(guest)
    const outsider = await agentOf((await company(office, 'elsewhere')).boss),
      foreign = connect(outsider),
      limited = await agentOf(mia, true)
    const id = await sheetWith(boss, 'Budget', [[7, '=A1*6']], acme.shared)
    const range = 'Sheet1!A1:B1'
    const revision = async () => numberIn(await boss.read(id, { what: 'outline' }))
    const prior = await revision()
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[8]] }])
    const baseRevision = await revision()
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
    const read = { id, what: 'content', revision: prior, place: range } as const
    const historic = good(await writer.act('fetch', read))
    const preview = historic.cells?.[0]?.[1]
    check('prior version', [prior, '=A1*6', 42], [historic.revision, preview?.formula, preview?.value])
    const restricted = await viewer.act('fetch', read)
    check('limited history', 'not_allowed', isRefusal(restricted) ? restricted.refused : 'read')
    const other = await foreign.act('fetch', read)
    check('foreign history', 'not_found', isRefusal(other) ? other.refused : 'read')
    const restore = { id, revision: prior, baseRevision, changeId: actor.changeId() }
    for (const [name, who, why] of [
      ['viewer restore', guest, 'not_allowed'],
      ['foreign restore', outsider, 'not_found'],
      ['read only restore', limited, 'not_allowed'],
    ] as const) {
      const request = { ...restore, changeId: who.changeId() }
      if (who === limited && surface === 'mcp') {
        const list = async (person: Caller) =>
          Schema.decodeUnknownSync(
            Schema.Struct({ result: Schema.Struct({ tools: Schema.Array(Schema.Struct({ name: Schema.String })) }) }),
          )((await askMcp(origin, person.key, 'tools/list')).json).result.tools.map((tool) => tool.name)
        expect(await list(actor)).toContain('restore')
        expect(await list(limited)).toEqual(['search', 'fetch', 'download', 'open'])
        const response = await askMcp(origin, limited.key, 'tools/call', { name: 'restore', arguments: request })
        const denied = Schema.decodeUnknownSync(
          Schema.Struct({ error: Schema.Struct({ code: Schema.Finite, message: Schema.String }) }),
        )(response.json)
        expect(denied.error.message).toContain('There is no tool called restore')
        expect(denied.error.code).toBe(-32602)
        check(name, true, denied.error.code === -32602)
        continue
      }
      const answer = await connect(who).act('restore', request)
      const result = isRefusal(answer) ? answer.refused : 'restored'
      if (who === limited) {
        expect(result).toBe(why)
        check(name, true, result === why)
      } else check(name, why, result)
    }
    for (const [name, input, why] of [
      ['changed base', { ...restore, baseRevision: prior }, 'changed_since'],
      ['future revision', { ...restore, revision: baseRevision + 1 }, 'invalid'],
      ['current revision', { ...restore, revision: baseRevision }, 'invalid'],
    ] as const) {
      const refusal = await writer.act('restore', { ...input, changeId: actor.changeId() })
      check(name, why, isRefusal(refusal) ? refusal.refused : 'restored')
    }
    check('untouched live workbook', [[8, 48]], await cellsIn(boss, id, range))
    const result = good(await writer.act('restore', restore))
    check('new revision', ['done', baseRevision + 1], [result.status, result.revision])
    const change = idIn(result, 'change')
    const retry = good(await writer.act('restore', restore))
    check('repeat without extra revision', [true, baseRevision + 1], [retry.change === change, await revision()])
    const values = async () =>
      good(await writer.act('fetch', { id, place: range, what: 'content' })).cells?.[0]?.map((c) => c.value)
    check('saved calculation', [7, 42], await values())
    const history = good(await writer.act('fetch', { id, what: 'history' }))
    check(
      'history with original actors',
      [
        [baseRevision + 1, 'mia'],
        [baseRevision, 'boss'],
        [prior, 'boss'],
      ],
      history.changes?.slice(0, 3).map((c) => [c.revision, c.by]),
    )
    const xml = OfficePackage.open(await given(boss, id)).text('xl/worksheets/sheet1.xml')
    check('xlsx formula and cache', true, xml?.includes('<f>A1*6</f><v>42</v>'))
    const reversed = good(await writer.act('undo', { of: [change], changeId: actor.changeId() }))
    check('undo restore', [8, 48], await values())
    good(await writer.act('undo', { of: [idIn(reversed, 'change')], changeId: actor.changeId() }))
    check('redo restore', [7, 42], await values())
    const reopened = openOffice(place, {
      types: await joinedTypes(new URL('../../../draw/fonts/', import.meta.url)),
      origin,
      server: 'reopened',
    })
    try {
      check('reopened result', [[7, 42]], await cellsIn(boss.on(reopened), id, range))
      check('intervening revision', [[8, 48]], await cellsIn(boss.on(reopened), id, range, { revision: baseRevision }))
    } finally {
      await reopened.close()
    }
    process.stdout.write('RECOVERY_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map(({ operation, actual }) => [operation, actual])
  } finally {
    await files.close()
  }
}
it('E07 P05 recovers historical workbook results through the installed SDK [cap:SH-66]', async () => {
  expect(await withInstalledClient(async (connect) => recover('sdk', () => connect))).toHaveLength(19)
}, 120000)
it('E07 P05 checks revision conflicts, retries, identity and durable formula restoration over HTTP and MCP [cap:SH-66]', async () => {
  const http = await recover(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await recover(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120000)
