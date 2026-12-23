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
      'Sales',
      [
        [null, 'West'],
        ['East', 10],
      ],
      acme.shared,
    )
    const range = 'Sheet1!A1:B2'
    const across = { edit: 'mergeCells', range, how: 'across' } satisfies WorkbookEdit
    const confirmed = { ...across, contentMayGo: true }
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

    const read = async () =>
      good(await client.act('fetch', { what: 'content', id, place: range })).cells?.map((row) =>
        row.map((cell) => cell.value ?? null),
      )
    const spans = async () => {
      const link = good(await client.act('download', { id, format: 'office' })),
        response = await fetch(idIn(link, 'url'))
      expect(response.status).toBe(200)
      const xml = new TextDecoder().decode(
        unpackFiles(new Uint8Array(await response.arrayBuffer())).get('xl/worksheets/sheet1.xml'),
      )
      return Array.from(xml.matchAll(/<mergeCell ref="([^"]+)"/g), (match) => match[1])
    }
    const undo = async (change: string) =>
      idIn(good(await client.act('undo', { of: [change], changeId: who.changeId() })), 'change')
    const viewer = await agentOf(await joins(office, acme, 'reader', 'viewer'))
    const outside = await agentOf((await company(office, 'other')).boss)
    check('foreign workbook', 'not_found', outcome(await connect(outside).act('fetch', { id, what: 'outline' })))

    const place = 'spreadsheet.mergeCells'
    const query = { id, what: 'capabilities', place } as const
    const [operation] = good(await client.act('fetch', query)).operations ?? []
    check(
      'discover merging',
      [place, 'editor', 'allowed', 'denied'],
      [
        operation?.id,
        operation?.role,
        operation?.permission,
        good(await connect(viewer).act('fetch', query)).operations?.[0]?.permission,
      ],
    )

    check('viewer merge', 'not_allowed', outcome(await connect(viewer).act('edit', await ask([confirmed], viewer))))
    check(
      'inspect affected cells',
      [
        [null, 'West'],
        ['East', 10],
      ],
      await read(),
    )
    const answer = await client.act('edit', await ask([{ edit: 'setCells', at: 'Sheet1!B2', values: [[88]] }, across]))
    check(
      'preview addresses',
      ['would_lose', true, true, false],
      [
        outcome(answer),
        isRefusal(answer) && answer.message.includes('Move B1 to A1'),
        isRefusal(answer) && answer.message.includes('Remove B2'),
        isRefusal(answer) && answer.message.includes('West'),
      ],
    )
    check(
      'no partial change',
      [
        [null, 'West'],
        ['East', 10],
      ],
      await read(),
    )
    const stale = { ...(await ask([confirmed])), exactRevision: true }
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[20]] }])
    check('stale merge', 'changed_since', outcome(await client.act('edit', stale)))
    await boss.edit(id, [{ edit: 'rangePolicy', range: 'Sheet1!B2', grants: [] }])
    check('restricted displacement', 'not_allowed', outcome(await client.act('edit', await ask([confirmed]))))
    await boss.edit(id, [{ edit: 'rangePolicy', range: 'Sheet1!B2', grants: null }])
    check(
      'reinspect after change',
      [
        [null, 'West'],
        ['East', 20],
      ],
      await read(),
    )
    const pending = good(client.prepare('edit', await ask([confirmed])))
    const sent = good(await pending.send()),
      again = good(await pending.send())
    check('retry merge', [true, ['A1:B1', 'A2:B2']], [sent.change === idIn(again, 'change'), await spans()])
    const prior = await undo(idIn(sent, 'change'))
    check(
      'undo merge',
      [
        [null, 'West'],
        ['East', 20],
      ],
      await read(),
    )
    await undo(prior)
    check('redo merge', ['A1:B1', 'A2:B2'], await spans())
    const split = good(await client.act('edit', await ask([{ edit: 'mergeCells', range, how: 'split' }])))
    check(
      'split anchors',
      [
        [],
        [
          ['West', null],
          ['East', null],
        ],
      ],
      [await spans(), await read()],
    )
    await undo(idIn(split, 'change'))
    check('undo split', ['A1:B1', 'A2:B2'], await spans())
    process.stdout.write('SPAN_RESULTS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('S29 M01 reviews displaced cells, merges by row and restores anchors through the installed SDK [cap:SH-04]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(14)
}, 120000)
it('S29 M01 reviews displaced cells, merges by row and restores anchors over HTTP and MCP [cap:SH-04]', async () => {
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
