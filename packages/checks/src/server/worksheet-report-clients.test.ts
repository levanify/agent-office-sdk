import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, emailOf, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
async function exercise(surface: 'sdk' | 'http' | 'mcp', access: (origin: string) => Connect) {
  const files = await openFiles()
  try {
    const { acme, mia, boss, office, origin } = files
    const who = await agentOf(mia),
      connect = access(origin),
      client = connect(who)

    const id = await sheetWith(boss, 'Report', [[10, 4, '=A1-B1']], acme.shared)
    const recipe = [
      { input: 'revenue', at: 'Sheet1!A1' },
      { input: 'cost', at: 'Sheet1!B1' },
    ]
    const inputs = { revenue: 17, cost: 5 }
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
    const outcome = (reply: unknown) => (isRefusal(reply) ? reply.refused : 'ok')

    const read = async (draft?: string) =>
      good(
        await client.act('fetch', {
          id,
          what: 'content',
          place: 'Sheet1!A1:C1',
          ...(draft === undefined ? {} : { draft }),
        }),
      )
    const values = async (draft?: string) => (await read(draft)).cells?.[0]?.map((cell) => cell.value)
    const before = (await read()).revision
    const run = (mode: 'preview' | 'apply', revision = before, actor = who) =>
      workbooks.prepareReport(connect(actor), { id, mode, recipe, inputs, revision, changeId: actor.changeId() })
    const viewer = await agentOf(await joins(office, acme, 'viewer', 'viewer'))
    const commenter = await agentOf(await joins(office, acme, 'commenter', 'commenter'))
    const outsider = await agentOf((await company(office, 'other')).boss)
    const reader = await agentOf(mia, true)
    for (const [role, actor] of [
      ['viewer', viewer],
      ['commenter', commenter],
      ['read-only delegation', reader],
    ] as const)
      check(role + ' denied', 'not_allowed', outcome(await run('apply', before, actor)))
    check('outside file', 'not_found', outcome(await run('preview', before, outsider)))
    const details = good(await client.act('fetch', { id, what: 'capabilities', limit: 500 }))
    check(
      'discover input and calculation',
      ['allowed', 'allowed'],
      ['setCells', 'recalculate'].map((name) => details.operations?.find((edit) => edit.name === name)?.permission),
    )
    const wrong = {
      id,
      mode: 'apply',
      revision: before,
      changeId: who.changeId(),
      inputs,
      recipe: [
        { input: 'revenue', at: 'Sheet1!A1' },
        { input: 'cost', at: 'sheet1!$A$1' },
      ],
    } as const
    check('duplicate resolved destination', 'invalid', outcome(await workbooks.prepareReport(client, wrong)))
    const preview = good(await run('preview')),
      privateResult = good(await preview.send()),
      draft = idIn(privateResult, 'draft')
    check('private result', [17, 5, 12], await values(draft))
    check('repeat preview', true, idIn(good(await preview.send()), 'draft') === draft)
    check('unpublished', [[10, 4, 6], before], [await values(), (await read()).revision])
    const closed = good(
      await client.act('merge', { id, draft, baseRevision: before, close: true, changeId: who.changeId() }),
    )
    check(
      'discard private preview',
      ['closed', [10, 4, 6], before],
      [closed.status, await values(), (await read()).revision],
    )
    const stale = good(await run('apply'))
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!D1', values: [[99]] }])
    check('reject stale at submit', 'changed_since', outcome(await stale.send()))
    check('reject stale at preparation', 'changed_since', outcome(await run('apply')))
    const range = 'Sheet1!B1'
    await boss.edit(id, [{ edit: 'rangePolicy', range, grants: [] }])
    const restricted = good(await run('apply', (await read()).revision))
    check('restricted second input', 'not_allowed', outcome(await restricted.send()))
    check('no partial first input', [10, 4, 6], await values())
    await boss.edit(id, [{ edit: 'rangePolicy', range, grants: null }])
    const revision = (await read()).revision,
      submit = good(await run('apply', revision))
    const result = good(await submit.send()),
      repeated = good(await submit.send()),
      change = idIn(result, 'change')
    check(
      'one version on retry',
      [true, true, true],
      [repeated.change === change, result.revision === revision + 1, repeated.revision === result.revision],
    )
    check('recalculated report', [17, 5, 12], await values())
    const history = good(await client.act('fetch', { id, what: 'history' }))
    const written = history.changes?.filter((item) => item.id === change)
    check(
      'attributed once',
      [1, true, true],
      [written?.length, written?.[0]?.request === result.request, written?.[0]?.by.toLowerCase().includes('mia')],
    )
    good(await client.act('undo', { of: [change], changeId: who.changeId() }))
    check('undo restores report', [10, 4, 6], await values())
    const removed = good(await run('apply', (await read()).revision))
    good(
      await boss.approve(
        await boss.send('share', {
          id: acme.shared,
          change: { kind: 'remove', from: emailOf(acme, 'mia') },
          changeId: boss.changeId(),
        }),
      ),
    )
    check('revoked after prepare', 'not_found', outcome(await removed.send()))
    process.stdout.write('REPORT_RESULTS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('T12 M01 compares authorized report previews and results through the installed SDK [cap:SH-83]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(19)
}, 120000)
it('T12 M01 compares authorized report previews and results over HTTP and MCP [cap:SH-83]', async () => {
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
