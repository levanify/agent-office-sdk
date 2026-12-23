import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import type { WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
async function exercise(surface: 'sdk' | 'http' | 'mcp', access: (origin: string) => Connect) {
  const files = await openFiles()
  try {
    const { acme, mia, boss, office, origin } = files
    const who = await agentOf(mia),
      connect = access(origin),
      client = connect(who)

    const id = await sheetWith(boss, 'Inputs', [[1, 10, 20, 30]], acme.shared)
    await boss.edit(id, [
      { edit: 'setName', name: 'Prices', means: 'Sheet1!C1:D1' },
      { edit: 'setCells', at: 'Sheet1!E1', values: [['=B1+SUM(Prices)']] },
      { edit: 'addSheet', name: 'Sales' },
      {
        edit: 'setCells',
        at: 'Sales!A1',
        values: [
          ['Region', 'Quarter', 'Sales'],
          ['East', 'Q1', 10],
          ['East', 'Q2', 11],
          ['West', 'Q2', 20],
        ],
      },
    ])
    await boss.edit(id, [
      {
        edit: 'setPivot',
        source: 'Sales!A1:C4',
        at: 'Sheet1!H20',
        rows: 'Region',
        columns: 'Quarter',
        values: 'Sales',
      },
    ])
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
    const ask = async (edits: readonly WorkbookEdit[], actor = who) => {
      const view = good(await connect(actor).act('fetch', { id, what: 'outline' }))
      return {
        id,
        request: view.request,
        seen: [view.seen],
        baseRevision: view.revision,
        changeId: actor.changeId(),
        edits: [...edits],
      }
    }

    const numbers = async (place: string) =>
      good(await connect(who).act('fetch', { id, what: 'content', place })).cells?.[0]?.map(
        (cell) => cell.value ?? null,
      )
    const first = 'Sheet1!B1:E1',
      second = 'Sheet1!B2:E2'
    const undo = async (change: string) =>
      idIn(good(await client.act('undo', { of: [change], changeId: who.changeId() })), 'change')
    const viewer = await agentOf(await joins(office, acme, 'reader', 'viewer'))
    const outside = await agentOf((await company(office, 'other')).boss)
    check('foreign workbook', 'not_found', outcome(await connect(outside).act('fetch', { id, what: 'outline' })))
    for (const edit of ['insertRows', 'deleteRows', 'insertColumns', 'deleteColumns', 'moveAxes']) {
      const place = 'spreadsheet.' + edit
      const query = { id, what: 'capabilities', place } as const
      const [operation] = good(await client.act('fetch', query)).operations ?? []
      check(
        'discover ' + edit,
        [place, 'editor', 'allowed', 'denied'],
        [
          operation?.id,
          operation?.role,
          operation?.permission,
          good(await connect(viewer).act('fetch', query)).operations?.[0]?.permission,
        ],
      )
    }
    const move = { edit: 'moveAxes', range: 'Sheet1!B:B', before: 'Sheet1!E:E' } satisfies WorkbookEdit
    check('viewer move', 'not_allowed', outcome(await connect(viewer).act('edit', await ask([move], viewer))))
    check(
      'cross worksheet destination',
      'invalid',
      outcome(await client.act('edit', await ask([{ ...move, before: 'Sales!E:E' }]))),
    )
    const broke = await ask([
      { edit: 'setCells', at: 'Sheet1!B1', values: [[99]] },
      { edit: 'moveAxes', range: 'Sales!3:3', before: 'Sales!7:7' },
    ])
    check('split report source', 'would_split', outcome(await client.act('edit', broke)))
    check('preserve earlier cells', [10, 20, 30, 60], await numbers(first))
    const stale = { ...(await ask([move])), exactRevision: true }
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[11]] }])
    check('stale movement', 'changed_since', outcome(await client.act('edit', stale)))
    const pending = good(client.prepare('edit', await ask([move])))
    const sent = good(await pending.send()),
      again = good(await pending.send())
    check('retry movement', [true, [20, 30, 11, 61]], [sent.change === idIn(again, 'change'), await numbers(first)])
    const prior = await undo(idIn(sent, 'change'))
    check('undo movement', [11, 20, 30, 61], await numbers(first))
    await undo(prior)
    check('redo movement', [20, 30, 11, 61], await numbers(first))
    good(await client.act('edit', await ask([{ edit: 'insertColumns', before: 'Sheet1!B:B', count: 1 }])))
    check('insert column', [null, 20, 30, 11, 61], await numbers('Sheet1!B1:F1'))
    good(await client.act('edit', await ask([{ edit: 'deleteColumns', columns: 'Sheet1!B:B' }])))
    check('delete column', [20, 30, 11, 61], await numbers(first))
    good(await client.act('edit', await ask([{ edit: 'insertRows', before: 'Sheet1!1:1', count: 1 }])))
    check('insert row', [20, 30, 11, 61], await numbers(second))
    const deleted = good(await client.act('edit', await ask([{ edit: 'deleteRows', rows: 'Sheet1!2:2' }])))
    check('delete row', [null, null, null, null], await numbers(second))
    await undo(idIn(deleted, 'change'))
    check('recover row and name', [20, 30, 11, 61], await numbers(second))
    process.stdout.write('AXIS_RESULTS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('S04 M01 reorders columns, restores named rows and refuses cross-sheet source splits through the installed SDK [cap:SH-02]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(19)
}, 120000)
it('S04 M01 reorders columns, restores named rows and refuses cross-sheet source splits over HTTP and MCP [cap:SH-02]', async () => {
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
