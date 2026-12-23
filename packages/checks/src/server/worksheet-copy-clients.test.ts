import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import type { WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'
import { given, importCopy, openFiles, sheetWith } from './changed-in-office.ts'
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
    const source = await sheetWith(
      boss,
      'Sales',
      [
        ['Region', 'Quarter', 'Sales'],
        ['East', 'Q1', 10],
        ['East', 'Q2', 11],
        ['West', 'Q2', 20],
      ],
      acme.shared,
    )
    await boss.edit(source, [
      { edit: 'setTable', name: 'Deals', range: 'Sheet1!A1:C4' },
      { edit: 'setName', sheet: 'Sheet1', name: 'SalesFigures', means: 'Sheet1!C2:C4' },
      { edit: 'setCells', at: 'Sheet1!E1', values: [['=SUM(SalesFigures)']] },
    ])
    const id = await importCopy(boss, source, 'xlsx', await given(boss, source), acme.shared)
    await boss.edit(id, [
      { edit: 'setPivot', source: 'Deals', at: 'Sheet1!F1', rows: 'Region', columns: 'Quarter', values: 'Sales' },
    ])
    await boss.edit(id, [
      { edit: 'addChart', name: 'Trend', on: 'Sheet1!F9', kind: 'column', data: { range: 'Sheet1!F2:H3' } },
    ])
    await boss.edit(id, [{ edit: 'setPivot', at: 'Sheet1!F1', chart: 'Sheet1!Trend' }])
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
    const outline = async () => good(await client.act('fetch', { id, what: 'outline' })).outline ?? []
    const order = async () =>
      (await outline()).filter((r) => ['Sheet1', 'Plan', 'Scratch'].includes(r.place)).map((r) => r.place)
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
    const read = async (place: string) =>
      good(await connect(who).act('fetch', { id, what: 'content', place })).cells?.[0]?.[0]?.value
    const totals = async () => Promise.all(['Sheet1!E1', 'Sheet1!I5', 'Plan!E1', 'Plan!I5'].map(read))
    const viewer = await agentOf(await joins(office, acme, 'reader', 'viewer'))
    const outside = await agentOf((await company(office, 'other')).boss)
    check('foreign workbook', 'not_found', outcome(await connect(outside).act('fetch', { id, what: 'outline' })))
    for (const edit of ['addSheet', 'copySheet', 'moveSheet', 'deleteSheet']) {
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
    const copy = { edit: 'copySheet', sheet: 'Sheet1', name: 'Plan' } satisfies WorkbookEdit
    check('refuse viewer', 'not_allowed', outcome(await connect(viewer).act('edit', await ask([copy], viewer))))
    check(
      'keep last tab',
      'last_sheet',
      outcome(await client.act('edit', await ask([{ edit: 'deleteSheet', sheet: 'Sheet1' }]))),
    )
    const stale = await ask([copy])
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!P10', values: [[1]] }])
    check('source changed', 'changed_since', outcome(await client.act('edit', stale)))
    const pending = good(client.prepare('edit', await ask([copy])))
    const added = good(await pending.send()),
      again = good(await pending.send())
    check('idempotent copy', [true, ['Sheet1', 'Plan']], [added.change === idIn(again, 'change'), await order()])
    const undo = good(await client.act('undo', { of: [idIn(added, 'change')], changeId: who.changeId() }))
    check('undo copy', ['Sheet1'], await order())
    good(await client.act('undo', { of: [idIn(undo, 'change')], changeId: who.changeId() }))
    check('redo copy', ['Sheet1', 'Plan'], await order())
    const scratch = { edit: 'addSheet', name: 'Scratch' } satisfies WorkbookEdit
    const refused = await client.act('edit', await ask([scratch, copy]))
    check('duplicate in a batch', [true, ['Sheet1', 'Plan']], [isRefusal(refused), await order()])
    good(await client.act('edit', await ask([scratch])))
    check('add worksheet', ['Sheet1', 'Plan', 'Scratch'], await order())
    good(
      await client.act(
        'edit',
        await ask([
          { edit: 'moveSheet', sheet: 'Plan', position: 1 },
          { edit: 'deleteSheet', sheet: 'Scratch' },
        ]),
      ),
    )
    check('move copy and remove scratch', ['Plan', 'Sheet1'], await order())
    const reports = (await outline()).filter((r) => r.title.startsWith('Pivot')).map((r) => r.title)
    check(
      'local chart and table',
      [true, true],
      [reports[0]?.includes('Deals2 · chart Plan!Trend'), reports[1]?.includes('Deals · chart Sheet1!Trend')],
    )
    check('initial totals', [41, 41, 41, 41], await totals())
    good(
      await client.act(
        'edit',
        await ask([
          { edit: 'setCells', at: 'Plan!C2', values: [[30]] },
          { edit: 'setPivot', at: 'Plan!F1' },
        ]),
      ),
    )
    check('isolated formula and report', [41, 41, 61, 61], await totals())
    process.stdout.write('COPY_RESULTS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('S09 M01 keeps separate worksheet and report identities across an imported workbook in the installed SDK [cap:SH-01]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(17)
}, 120000)
it('S09 M01 keeps separate worksheet and report identities across an imported workbook over HTTP and MCP [cap:SH-01]', async () => {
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
