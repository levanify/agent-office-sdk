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
      'Report',
      [
        [1, 2],
        [3, 4],
      ],
      acme.shared,
    )
    await boss.edit(id, [
      { edit: 'addSheet', position: 2, name: 'Next period' },
      {
        edit: 'setCells',
        at: "'Next period'!C4",
        values: [
          [7, 8],
          [9, 10],
        ],
      },
    ])
    const target = "'Next period'!C4"
    const sequence = {
      edit: 'recordOperations',
      action: 'replay',
      steps: [
        { edit: 'setStyle', range: 'A1:B1', numberFormat: '0.0' },
        { edit: 'setStyle', range: 'B1:B2', numberFormat: '0.00' },
      ],
      parameters: { target },
    } satisfies WorkbookEdit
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

    const current = async () =>
      good(await client.act('fetch', { id, what: 'content', place: target + ':D5' })).cells?.map((row) =>
        row.map((cell) => cell.shown ?? String(cell.value)),
      )
    const exported = async () => {
      const link = good(await client.act('download', { id, format: 'office' })),
        response = await fetch(idIn(link, 'url'))
      expect(response.status).toBe(200)
      const xml = new TextDecoder().decode(
        unpackFiles(new Uint8Array(await response.arrayBuffer())).get('xl/worksheets/sheet2.xml'),
      )
      return ['C4', 'D4', 'D5'].map(
        (cell) => new RegExp('<c\\b[^>]*r="' + cell + '"[^>]*>').exec(xml)?.[0].includes(' s="') === true,
      )
    }
    const undo = async (change: string) =>
      idIn(good(await client.act('undo', { of: [change], changeId: who.changeId() })), 'change')
    const viewer = await agentOf(await joins(office, acme, 'reader', 'viewer'))
    const outside = await agentOf((await company(office, 'other')).boss)
    check('foreign workbook', 'not_found', outcome(await connect(outside).act('fetch', { id, what: 'outline' })))

    for (const edit of ['recordOperations']) {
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

    const commenter = await agentOf(await joins(office, acme, 'commenter', 'commenter'))
    for (const [role, actor] of [
      ['viewer', viewer],
      ['commenter', commenter],
    ] as const)
      check(role + ' replay', 'not_allowed', outcome(await connect(actor).act('edit', await ask([sequence], actor))))
    const before = [
        ['7', '8'],
        ['9', '10'],
      ],
      after = [
        ['7.0', '8.00'],
        ['9', '10.00'],
      ]
    check(
      'outside worksheet',
      'invalid',
      outcome(await client.act('edit', await ask([{ ...sequence, parameters: { target: 'Sheet1!XFD1048576' } }]))),
    )
    const stale = { ...(await ask([sequence])), exactRevision: true }
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[4]] }])
    check('stale target', 'changed_since', outcome(await client.act('edit', stale)))
    const range = "'Next period'!D5"
    await boss.edit(id, [{ edit: 'rangePolicy', range, grants: [] }])
    check('restricted second step', 'not_allowed', outcome(await client.act('edit', await ask([sequence]))))
    check('first step rolled back', before, await current())
    await boss.edit(id, [{ edit: 'rangePolicy', range, grants: null }])
    await boss.edit(id, [{ edit: 'protectSheet', sheet: 'Next period', on: true }])
    check(
      'protected batch',
      'not_allowed',
      outcome(
        await client.act('edit', await ask([{ edit: 'setStyle', range: 'Sheet1!A1', numberFormat: '0.00' }, sequence])),
      ),
    )
    const first = good(await client.act('fetch', { id, what: 'content', place: 'Sheet1!A1' })).cells?.[0]?.[0]
    check('earlier edit rolled back', [4, null], [first?.value, first?.shown ?? null])
    await boss.edit(id, [{ edit: 'protectSheet', sheet: 'Next period', on: false }])
    const pending = good(client.prepare('edit', await ask([sequence])))
    const sent = good(await pending.send()),
      again = good(await pending.send())
    check('retry once', [true, true], [sent.change === idIn(again, 'change'), sent.revision === again.revision])
    check('overlapping steps', after, await current())
    const back = await undo(idIn(sent, 'change'))
    check('one undo', before, await current())
    await undo(back)
    check('redo', after, await current())
    check('saved formatting', [true, true, true], await exported())
    process.stdout.write('RECIPE_RESULTS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('S07 M01 compares recorded formatting and protection through the installed SDK [cap:SH-82] [cap:CMD-SPREADSHEET-RECORD-OPERATIONS]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(15)
}, 120000)
it('S07 M01 compares recorded formatting and protection over HTTP and MCP [cap:SH-82] [cap:CMD-SPREADSHEET-RECORD-OPERATIONS]', async () => {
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
