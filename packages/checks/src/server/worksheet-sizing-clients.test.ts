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

    const id = await sheetWith(boss, 'Summary', [['MWMW Net']], acme.shared)
    const at = 'Sheet1!A1',
      columns = 'Sheet1!A:A',
      rowsOf = 'Sheet1!1:1'
    await boss.edit(id, [
      { edit: 'setTextStyle', at, from: 0, to: 4, font: { name: 'Arial', size: 28, bold: true } },
      { edit: 'setSize', columns, size: 90 },
      { edit: 'setSize', rows: rowsOf, size: 45 },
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

    const dimensions = async () => {
      const link = good(await client.act('download', { id, format: 'office' }))
      const response = await fetch(idIn(link, 'url'))
      expect(response.status).toBe(200)
      const xml = new TextDecoder().decode(
        unpackFiles(new Uint8Array(await response.arrayBuffer())).get('xl/worksheets/sheet1.xml'),
      )
      return [
        Math.round(Number(/<col\b[^>]*\bwidth="([^"]+)"/.exec(xml)?.[1]) * 7),
        Number(/<row\b[^>]*\bht="([^"]+)"/.exec(xml)?.[1] ?? 0),
      ]
    }
    const undo = async (change: string) =>
      idIn(good(await client.act('undo', { of: [change], changeId: who.changeId() })), 'change')
    const viewer = await agentOf(await joins(office, acme, 'reader', 'viewer'))
    const outside = await agentOf((await company(office, 'other')).boss)
    check('foreign workbook', 'not_found', outcome(await connect(outside).act('fetch', { id, what: 'outline' })))

    const place = 'spreadsheet.setSize'
    const query = { id, what: 'capabilities', place } as const
    const [operation] = good(await client.act('fetch', query)).operations ?? []
    check(
      'discover sizing',
      [place, 'editor', 'allowed', 'denied'],
      [
        operation?.id,
        operation?.role,
        operation?.permission,
        good(await connect(viewer).act('fetch', query)).operations?.[0]?.permission,
      ],
    )
    const fit = { edit: 'setSize', columns, size: 'fit' } satisfies WorkbookEdit
    check('viewer sizing', 'not_allowed', outcome(await connect(viewer).act('edit', await ask([fit], viewer))))
    check('manual dimensions', [120, 45], await dimensions())
    check('two axes', 'invalid', outcome(await client.act('edit', await ask([{ ...fit, rows: rowsOf }]))))
    check(
      'excessive row height',
      'invalid',
      outcome(await client.act('edit', await ask([fit, { edit: 'setSize', rows: rowsOf, size: 410 }]))),
    )
    check('atomic refusal', [120, 45], await dimensions())
    const stale = { ...(await ask([fit])), exactRevision: true }
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!B3', values: [[88]] }])
    check('stale sizing', 'changed_since', outcome(await client.act('edit', stale)))
    const pending = good(client.prepare('edit', await ask([fit, { edit: 'setSize', rows: rowsOf, size: 'fit' }])))
    const sent = good(await pending.send()),
      again = good(await pending.send())
    check('retry sizing', [true, [163, 0]], [sent.change === idIn(again, 'change'), await dimensions()])
    const prior = await undo(idIn(sent, 'change'))
    check('undo sizing', [120, 45], await dimensions())
    await undo(prior)
    check('redo sizing', [163, 0], await dimensions())
    good(
      await client.act(
        'edit',
        await ask([
          { edit: 'setSize', columns, size: 39 },
          { edit: 'setSize', rows: rowsOf, size: 36 },
        ]),
      ),
    )
    check('resize both axes', [52, 36], await dimensions())
    check(
      'unchanged content',
      'MWMW Net',
      good(await client.act('fetch', { id, what: 'content', place: at })).cells?.[0]?.[0]?.value,
    )
    process.stdout.write('SIZING_RESULTS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('S08 M01 fits styled content, restores manual dimensions and rejects excessive sizing through the installed SDK [cap:SH-03]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(13)
}, 120000)
it('S08 M01 fits styled content, restores manual dimensions and rejects excessive sizing over HTTP and MCP [cap:SH-03]', async () => {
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
