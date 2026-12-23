import { unpackFiles } from '@office/ooxml'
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

    const id = await sheetWith(boss, 'Summary', [['Heading']], acme.shared)
    const sheet = 'Sheet1'
    const freeze = { edit: 'setSheetView', sheet, frozenRows: 2, frozenColumns: 2 } satisfies WorkbookEdit
    const hide = { edit: 'setHidden', rows: 'Sheet1!3:4', hidden: true } satisfies WorkbookEdit
    const hideColumns = { edit: 'setHidden', columns: 'Sheet1!C:D', hidden: true } satisfies WorkbookEdit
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

    const pane = async () => {
      const link = good(await client.act('download', { id, format: 'office' })),
        response = await fetch(idIn(link, 'url'))
      expect(response.status).toBe(200)
      const xml = new TextDecoder().decode(
        unpackFiles(new Uint8Array(await response.arrayBuffer())).get('xl/worksheets/sheet1.xml'),
      )
      const tag = /<pane\b[^>]*>/.exec(xml)?.[0]
      return tag === undefined
        ? null
        : [
            Number(/ySplit="(\d+)"/.exec(tag)?.[1]),
            Number(/xSplit="(\d+)"/.exec(tag)?.[1]),
            /topLeftCell="([^"]+)"/.exec(tag)?.[1],
          ]
    }
    const undo = async (change: string) =>
      idIn(good(await client.act('undo', { of: [change], changeId: who.changeId() })), 'change')
    const viewer = await agentOf(await joins(office, acme, 'reader', 'viewer'))
    const outside = await agentOf((await company(office, 'other')).boss)
    check('foreign workbook', 'not_found', outcome(await connect(outside).act('fetch', { id, what: 'outline' })))

    for (const edit of ['setSheetView', 'setHidden']) {
      const place = 'spreadsheet.' + edit,
        query = { id, what: 'capabilities', place } as const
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
    check('viewer freeze', 'not_allowed', outcome(await connect(viewer).act('edit', await ask([freeze], viewer))))
    check(
      'mixed axes',
      'invalid',
      outcome(await client.act('edit', await ask([freeze, { ...hide, columns: 'Sheet1!C:D' }]))),
    )
    check('no partial change', null, await pane())
    const stale = { ...(await ask([freeze])), exactRevision: true }
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!E5', values: [['Detail']] }])
    check('stale freeze', 'changed_since', outcome(await client.act('edit', stale)))
    const pending = good(client.prepare('edit', await ask([freeze, hide, hideColumns])))
    const sent = good(await pending.send()),
      again = good(await pending.send())
    check('retry hidden headers', [true, [2, 2, 'E5']], [sent.change === idIn(again, 'change'), await pane()])
    const insert = good(
      await client.act(
        'edit',
        await ask([
          { edit: 'insertRows', before: 'Sheet1!2', count: 1 },
          { edit: 'insertColumns', before: 'Sheet1!B:B', count: 1 },
        ]),
      ),
    )
    check('insert before header', [3, 3, 'F6'], await pane())
    const prior = await undo(idIn(insert, 'change'))
    check('undo insert', [2, 2, 'E5'], await pane())
    await undo(prior)
    check('redo insert', [3, 3, 'F6'], await pane())
    good(
      await client.act(
        'edit',
        await ask([
          { edit: 'deleteRows', rows: 'Sheet1!2:2' },
          { edit: 'deleteColumns', columns: 'Sheet1!B:B' },
        ]),
      ),
    )
    check('delete inside header', [2, 2, 'E5'], await pane())
    good(
      await client.act(
        'edit',
        await ask([
          { ...hide, hidden: false },
          { ...hideColumns, hidden: false },
        ]),
      ),
    )
    check('show lines', [2, 2, 'C3'], await pane())
    await boss.edit(id, [{ edit: 'protectSheet', sheet, on: true }])
    check('protected rows', 'not_allowed', outcome(await client.act('edit', await ask([hide]))))
    check('protected columns', 'not_allowed', outcome(await client.act('edit', await ask([hideColumns]))))
    process.stdout.write('PANE_RESULTS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('S08 M01 adjusts pane origins after editing hidden and frozen axes through the installed SDK [cap:SH-05]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(15)
}, 120000)
it('S08 M01 adjusts pane origins after editing hidden and frozen axes over HTTP and MCP [cap:SH-05]', async () => {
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
