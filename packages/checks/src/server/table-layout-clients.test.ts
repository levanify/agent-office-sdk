import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (agent: Caller, origin: string) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', connect: Connect) {
  const files = await openFiles()
  try {
    const { boss, origin } = files
    const agent = await agentOf(boss)
    const client = connect(agent, origin)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Grid', in: files.acme.shared }))
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly actual: unknown
      readonly expected: unknown
    }[] = []
    function record(operation: string, expected: unknown, actual: unknown) {
      expect(actual).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const table = 'table 1'
    const settings = { spaceBefore: 0, spaceAfter: 0, lineSpacing: { points: 16 } }
    const cell = (text: string) => ({ text, paragraph: settings })
    await boss.edit(id, [
      {
        edit: 'setSection',
        section: 'all',
        paper: { width: 270, height: 160 },
        margins: { left: 20, right: 20, top: 20, bottom: 20 },
      },
      {
        edit: 'addTable',
        where: 'end',
        headingRows: 1,
        totalRow: false,
        columnWidths: [180],
        content: [[cell('Label')], [cell('North')], [cell('A\vB\vC\vD')]],
      },
      { edit: 'setTableLayout', table, rowHeights: [24, 54], rowsMayBreak: true },
    ])
    const inspect = async (place: string, who = client) => {
      const item = good(await who.act('fetch', { id, what: 'object', place: table + ' ' + place })).objects?.[0]
      if (item?.documentCell === undefined) throw Error('Missing table cell')
      return item.documentCell
    }
    const permissions = async (operation: string): Promise<readonly [string | undefined, string[]]> => {
      const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.' + operation }))
        .operations?.[0]
      return [
        info?.permission,
        Object.keys(
          Schema.decodeUnknownSync(Schema.Struct({ properties: Schema.Record(Schema.String, Schema.Unknown) }))(
            info?.schema,
          ).properties,
        ),
      ]
    }
    const [write, writeKeys] = await permissions('setTableCells')
    const [move, moveKeys] = await permissions('setTableLayout')
    record(
      'discover layout',
      ['allowed', 'allowed', true, true, true, true],
      [
        write,
        move,
        writeKeys.includes('style'),
        moveKeys.includes('columnWidths'),
        moveKeys.includes('headingRows'),
        moveKeys.includes('rowsMayBreak'),
      ],
    )
    const current = async (who = client) => good(await who.act('fetch', { id, what: 'object', place: table }))
    const command = async (rowsMayBreak: boolean, width: number, who = client, changeId = agent.changeId()) => {
      const base = await current(who)
      return {
        id,
        request: base.request,
        seen: [base.seen],
        baseRevision: base.revision,
        changeId,
        edits: [
          {
            edit: 'setTableCells',
            table,
            cells: 'A2',
            style: {
              fill: '#DDEEFF',
              vertical: 'middle',
              paragraph: { align: 'right' },
              borders: { bottom: { width: 2, colour: '#325784' } },
            },
          },
          { edit: 'setTableLayout', table, rowsMayBreak, columnWidths: [width] },
        ],
      }
    }
    const initial = await inspect('A3')
    const row = initial.flow?.row
    if (row === undefined) throw Error('No row identity')
    const position = async (operation: string, split: boolean) => {
      const heading = (await inspect('A1')).flow
      const body = (await inspect('A3')).flow
      record(
        operation,
        [
          true,
          1,
          split,
          [
            [1, false],
            [2, true],
          ],
          split
            ? [
                [1, 3, false],
                [2, 3, false],
              ]
            : [[2, 3, false]],
        ],
        [
          row === body?.row,
          body?.headingRows,
          body?.rowsMayBreak,
          heading?.fragments?.map((c) => [c.page, c.repeated]),
          body?.fragments?.map((c) => [c.page, c.row, c.repeated]),
        ],
      )
    }
    await position('split row', true)
    const prepared = good(client.prepare('edit', await command(false, 160)))
    const stale = await command(true, 170)
    const first = good(await prepared.send()),
      again = good(await prepared.send())
    if (first.change === undefined) throw Error('Missing change')
    record('retry layout', [2, 2, true], [first.revision, again.revision, first.change === again.change])
    await position('keep row', false)
    const style = (await inspect('A2')).format
    const below = (await inspect('A3')).format
    record(
      'resolved style',
      [160, 'middle', 'right', '#DDEEFF', 2, '#325784'],
      [
        style?.width,
        style?.vertical,
        style?.alignment,
        style?.fill,
        style?.borders.bottom?.width,
        below?.borders.top?.colour,
      ],
    )
    const denied = async (operation: string, expected: string, input: typeof stale, who = client) => {
      const result = await who.act('edit', input)
      record(operation, [expected, 2], [isRefusal(result) ? result.refused : 'accepted', (await current()).revision])
    }
    await denied('deny stale layout', 'changed_since', stale)
    await denied('deny invalid width', 'invalid', await command(true, 1300))
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    record(
      'viewer layout',
      [160, false],
      [(await inspect('A2', viewer)).format?.width, (await inspect('A3', viewer)).flow?.rowsMayBreak],
    )
    await denied('deny viewer layout', 'not_allowed', await command(true, 170, viewer, person.changeId()), viewer)
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const foreign = await outsider.act('fetch', { id, what: 'object', place: table + ' A3' })
    record('deny unrelated layout', 'not_found', isRefusal(foreign) ? foreign.refused : 'accepted')
    good(await client.act('undo', { of: [first.change], changeId: agent.changeId() }))
    await position('restore split', true)
    record('restore width', [3, 180], [(await current()).revision, (await inspect('A2')).format?.width])
    process.stdout.write('TABLE_LAYOUT_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W03 T13 inspects styled rows and their page fragments through the installed client [cap:DO-31] [cap:DO-32]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(12)
  })
}, 120_000)
it('W03 compares table styling and repeated rows on HTTP and MCP [cap:DO-31] [cap:DO-32]', async () => {
  const http = await compare('http', (agent, origin) => {
    const caller = overHttp(agent, origin).caller
    return actionClient((name, body) => caller.send(name, body))
  })
  const mcp = await compare('mcp', (agent, origin) => {
    const caller = overMcp(agent, origin)
    return actionClient((name, body) => caller.send(name, body))
  })
  expect(http).toEqual(mcp)
}, 120_000)
