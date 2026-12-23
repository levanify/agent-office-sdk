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

    const id = await sheetWith(
      boss,
      'Margins',
      [
        [2, '=A1*3'],
        [5, 9],
      ],
      acme.shared,
    )
    const from = 'Sheet1!B1',
      to = 'Sheet1!B2'
    await boss.edit(id, [
      { edit: 'setStyle', range: from, numberFormat: '0.00' },
      { edit: 'setStyle', range: to, numberFormat: '0.0' },
    ])
    const copy = { edit: 'copyCells', from, to } satisfies WorkbookEdit
    const values = { ...copy, what: 'values' } satisfies WorkbookEdit
    const formulas = { ...copy, what: 'formulas' } satisfies WorkbookEdit
    const formats = { ...copy, what: 'formats' } satisfies WorkbookEdit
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

    const current = async () => {
      const cell = good(await client.act('fetch', { id, what: 'content', place: to })).cells?.[0]?.[0]
      return [cell?.value ?? null, cell?.formula ?? null, cell?.shown ?? null]
    }
    const exported = async () => {
      const link = good(await client.act('download', { id, format: 'office' })),
        response = await fetch(idIn(link, 'url'))
      expect(response.status).toBe(200)
      const xml = new TextDecoder().decode(
        unpackFiles(new Uint8Array(await response.arrayBuffer())).get('xl/worksheets/sheet1.xml'),
      )
      return /<c\b[^>]*r="B2"[^>]*>(.*?)<\/c>/.exec(xml)?.[1]?.includes('A2*3')
    }
    const undo = async (change: string) =>
      idIn(good(await client.act('undo', { of: [change], changeId: who.changeId() })), 'change')
    const viewer = await agentOf(await joins(office, acme, 'reader', 'viewer'))
    const outside = await agentOf((await company(office, 'other')).boss)
    check('foreign workbook', 'not_found', outcome(await connect(outside).act('fetch', { id, what: 'outline' })))

    for (const edit of ['copyCells']) {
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

    check('viewer paste', 'not_allowed', outcome(await connect(viewer).act('edit', await ask([values], viewer))))
    check(
      'second paste outside worksheet',
      'invalid',
      outcome(
        await client.act('edit', await ask([formats, { ...copy, from: 'Sheet1!A1:B2', to: 'Sheet1!XFD1048576' }])),
      ),
    )
    check('rollback without style change', [9, null, '9.0'], await current())
    const stale = { ...(await ask([values])), exactRevision: true }
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[4]] }])
    check('stale source', 'changed_since', outcome(await client.act('edit', stale)))
    await boss.edit(id, [{ edit: 'rangePolicy', range: to, grants: [] }])
    check('restricted target', 'not_allowed', outcome(await client.act('edit', await ask([formats]))))
    await boss.edit(id, [{ edit: 'rangePolicy', range: to, grants: null }])
    const pending = good(client.prepare('edit', await ask([values])))
    const sent = good(await pending.send()),
      again = good(await pending.send())
    check('retry values', [true, [12, null, '12.0']], [sent.change === idIn(again, 'change'), await current()])
    good(await client.act('edit', await ask([formulas])))
    check('rebased formula', [15, '=A2*3', '15.0'], await current())
    const formatted = good(await client.act('edit', await ask([formats])))
    check('formats only', [15, '=A2*3', '15.00'], await current())
    const undone = await undo(idIn(formatted, 'change'))
    check('undo format', [15, '=A2*3', '15.0'], await current())
    await undo(undone)
    check('redo format', [15, '=A2*3', '15.00'], await current())
    check('saved formula', true, await exported())
    await boss.edit(id, [
      { edit: 'protectSheet', sheet: 'Sheet1', on: true, editable: to, allowed: [] },
      { edit: 'setCells', at: to, values: [[3]] },
    ])
    check('unlocked result receives values', 'ok', outcome(await client.act('edit', await ask([values]))))
    await boss.edit(id, [
      { edit: 'protectSheet', sheet: 'Sheet1', on: false },
      { edit: 'setStyle', range: to, numberFormat: '0.0' },
      { edit: 'protectSheet', sheet: 'Sheet1', on: true, editable: to, allowed: [] },
    ])
    check(
      'format permission required',
      'not_allowed',
      outcome(await client.act('edit', await ask([{ edit: 'setCells', at: to, values: [[0]] }, formats]))),
    )
    check('protected batch rollback', [12, null, '12.0'], await current())
    await boss.edit(id, [
      { edit: 'protectSheet', sheet: 'Sheet1', on: false },
      { edit: 'setStyle', range: to, locked: true },
      { edit: 'protectSheet', sheet: 'Sheet1', on: true, allowed: ['formatCells'] },
    ])
    check('format locked result', 'ok', outcome(await client.act('edit', await ask([formats]))))
    check('locked formula refused', 'not_allowed', outcome(await client.act('edit', await ask([formulas]))))
    check('protected result preserved', [12, null, '12.00'], await current())
    process.stdout.write('PASTE_RESULTS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('S19 M01 compares selective paste and protection through the installed SDK [cap:SH-07]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(19)
}, 120000)
it('S19 M01 compares selective paste and protection over HTTP and MCP [cap:SH-07]', async () => {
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
