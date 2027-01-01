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
    const content = [
      ['Name', 'Code', 'Value'],
      ['North', 'Alpha', 'On'],
      ['South', 'Beta', 'Off'],
    ]
    await boss.edit(id, [{ edit: 'addTable', where: 'end', content, headingRows: 1, totalRow: false }])
    const inspect = async (place: string) => {
      const value = good(await client.act('fetch', { id, what: 'object', place })).objects?.[0]
      if (value === undefined) throw Error('Missing table object ' + place)
      return value
    }
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.mergeTableCells' }))
      .operations?.[0]
    const fields = Schema.decodeUnknownSync(
      Schema.Struct({
        properties: Schema.Struct({
          merge: Schema.Struct({ type: Schema.String }),
          cells: Schema.Struct({ type: Schema.String }),
        }),
      }),
    )(info?.schema).properties
    record('discover merge', ['allowed', 'boolean', 'string'], [info?.permission, fields.merge.type, fields.cells.type])
    const target = await inspect(table + ' A2')
    const tableId = (await inspect(table)).id
    const read = async () => good(await client.act('fetch', { id, what: 'object', place: table }))
    const command = async (cells: string, merge: boolean) => {
      const base = await read()
      return {
        id,
        request: base.request,
        seen: [base.seen],
        baseRevision: base.revision,
        changeId: agent.changeId(),
        edits: [{ edit: 'mergeTableCells', table: tableId, cells, merge }],
      }
    }
    const check = async (operation: string, revision: number, anchor: string, size: number) => {
      const item = await inspect(target.id)
      const span = item.documentCell
      record(
        operation,
        [revision, anchor, size, size, true, true, 'North\nAlpha\nSouth\nBeta'],
        [
          (await read()).revision,
          span?.anchor,
          span?.rowSpan,
          span?.columnSpan,
          span?.table === tableId,
          item.id === target.id,
          item.text,
        ],
      )
    }
    const key = good(client.prepare('edit', await command('A2:B3', true)))
    const stale = await command('A2:B3', true)
    const first = good(await key.send()),
      again = good(await key.send())
    record(
      'retry merge',
      [2, 2, true],
      [first.revision, again.revision, first.change !== undefined && first.change === again.change],
    )
    await check('read rectangle', 2, 'A2', 2)
    const refuse = async (operation: string, expected: string, input: typeof stale, who = client) => {
      const response = await who.act('edit', input)
      record(operation, expected, isRefusal(response) ? response.refused : 'accepted')
    }
    await refuse('deny stale merge', 'changed_since', stale)
    await refuse('reject cut', 'invalid', await command('B2:C3', true))
    await boss.edit(id, [{ edit: 'insertTableRows', table, before: 2, content: [['West', 'Code', 'On']] }])
    await check('after row insertion', 3, 'A3', 2)
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    const basis = good(await viewer.act('fetch', { id, what: 'object', place: table }))
    const proposed = await command(target.id, false)
    await refuse(
      'deny viewer split',
      'not_allowed',
      { ...proposed, request: basis.request, seen: [basis.seen], changeId: person.changeId() },
      viewer,
    )
    const split = good(await client.act('edit', proposed))
    if (split.change === undefined) throw Error('Missing split change')
    await check('split by retained ID', 4, 'A3', 1)
    const rest = await Promise.all(
      ['B3', 'A4', 'B4'].map(async (address) => (await inspect(table + ' ' + address)).text),
    )
    record('new cells', ['', '', ''], rest)
    good(await client.act('undo', { of: [split.change], changeId: agent.changeId() }))
    await check('undo split', 5, 'A3', 2)
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place: table })
    if (!isRefusal(denied)) throw Error('Foreign table disclosed')
    expect(denied.message).not.toMatch(/Alpha|North/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('DO30_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W03 T13 inspects and splits a moved merged cell through the installed client [cap:DO-30]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(11)
  })
}, 120_000)
it('W03 compares retained cell spans after insert, split and undo on HTTP and MCP [cap:DO-30]', async () => {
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
