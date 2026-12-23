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
    const outer = { edit: 'setGroup', rows: 'Sheet1!2:6', level: 1 } satisfies WorkbookEdit
    const inner = { edit: 'setGroup', rows: 'Sheet1!3:4', level: 2, closed: true } satisfies WorkbookEdit
    const close = { edit: 'setGroup', rows: 'Sheet1!2:6', closed: true } satisfies WorkbookEdit
    const open = { edit: 'setGroup', rows: 'Sheet1!2:7', closed: false } satisfies WorkbookEdit
    const hide = { edit: 'setHidden', rows: 'Sheet1!2:2', hidden: true } satisfies WorkbookEdit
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

    const outline = async () => {
      const link = good(await client.act('download', { id, format: 'office' })),
        response = await fetch(idIn(link, 'url'))
      expect(response.status).toBe(200)
      const xml = new TextDecoder().decode(
        unpackFiles(new Uint8Array(await response.arrayBuffer())).get('xl/worksheets/sheet1.xml'),
      )

      const hidden: number[] = [],
        collapsed: number[] = []
      for (const [row] of xml.matchAll(/<row\b[^>]*>/g)) {
        const at = Number(/\br="(\d+)"/.exec(row)?.[1])
        if (row.includes('hidden="1"')) hidden.push(at)
        if (row.includes('collapsed="1"')) collapsed.push(at)
      }
      return [hidden, collapsed]
    }
    const undo = async (change: string) =>
      idIn(good(await client.act('undo', { of: [change], changeId: who.changeId() })), 'change')
    const viewer = await agentOf(await joins(office, acme, 'reader', 'viewer'))
    const outside = await agentOf((await company(office, 'other')).boss)
    check('foreign workbook', 'not_found', outcome(await connect(outside).act('fetch', { id, what: 'outline' })))

    for (const edit of ['setGroup', 'setHidden']) {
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

    check('viewer fold', 'not_allowed', outcome(await connect(viewer).act('edit', await ask([close], viewer))))
    check(
      'mixed axes',
      'invalid',
      outcome(await client.act('edit', await ask([outer, { ...inner, columns: 'Sheet1!B:C' }]))),
    )
    check('depth limit', 'too_deep', outcome(await client.act('edit', await ask([hide, { ...outer, level: 8 }]))))
    check('no partial change', [[], []], await outline())
    const stale = { ...(await ask([close])), exactRevision: true }
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A3', values: [['Detail']] }])
    check('stale close', 'changed_since', outcome(await client.act('edit', stale)))
    await boss.edit(id, [{ edit: 'rangePolicy', range: 'Sheet1!B7', grants: [] }])
    check('restricted summary', 'not_allowed', outcome(await client.act('edit', await ask([outer, close]))))
    await boss.edit(id, [{ edit: 'rangePolicy', range: 'Sheet1!B7', grants: null }])
    const pending = good(client.prepare('edit', await ask([outer, hide, inner, close])))
    const sent = good(await pending.send()),
      again = good(await pending.send())
    check(
      'retry close',
      [
        true,
        [
          [2, 3, 4, 5, 6],
          [5, 7],
        ],
      ],
      [sent.change === idIn(again, 'change'), await outline()],
    )
    good(await client.act('edit', await ask([{ edit: 'insertRows', before: 'Sheet1!4', count: 1 }])))
    check(
      'insert detail',
      [
        [2, 3, 4, 5, 6, 7],
        [6, 8],
      ],
      await outline(),
    )
    const opened = good(await client.act('edit', await ask([open])))
    check('open parent', [[2, 3, 4, 5], [6]], await outline())
    const restored = await undo(idIn(opened, 'change'))
    check(
      'undo open',
      [
        [2, 3, 4, 5, 6, 7],
        [6, 8],
      ],
      await outline(),
    )
    await undo(restored)
    check('redo open', [[2, 3, 4, 5], [6]], await outline())
    good(await client.act('edit', await ask([{ ...open, rows: 'Sheet1!3:5' }])))
    check('open child', [[2], []], await outline())
    await boss.edit(id, [{ edit: 'protectSheet', sheet, on: true }])
    check('protected group', 'not_allowed', outcome(await client.act('edit', await ask([close]))))
    process.stdout.write('OUTLINE_RESULTS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('S08 M01 reopens nested groups without showing independent hidden rows through the installed SDK [cap:SH-06]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(16)
}, 120000)
it('S08 M01 reopens nested groups without showing independent hidden rows over HTTP and MCP [cap:SH-06]', async () => {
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
