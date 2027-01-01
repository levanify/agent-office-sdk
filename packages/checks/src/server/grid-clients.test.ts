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
      ['Name', 'Sales', 'Costs'],
      ['North', 'Red', 'Low'],
      ['South', 'Blue', 'High'],
    ]
    await boss.edit(id, [{ edit: 'addTable', where: 'end', content, headingRows: 1, totalRow: false }])
    const cell = async (name: string) => {
      const entry = good(await client.act('fetch', { id, what: 'object', place: table + ' ' + name })).objects?.[0]
      if (entry === undefined) throw Error('Missing cell ' + name)
      return entry
    }
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.setTableLayout' }))
      .operations?.[0]
    const schema = Schema.decodeUnknownSync(
      Schema.Struct({
        properties: Schema.Struct({
          move: Schema.Struct({
            properties: Schema.Struct({ axis: Schema.Struct({ enum: Schema.Array(Schema.String) }) }),
          }),
        }),
      }),
    )(info?.schema)
    record(
      'discover table axes',
      { permission: 'allowed', axes: ['row', 'column'] },
      { permission: info?.permission, axes: schema.properties.move.properties.axis.enum },
    )
    const original = await cell('B3')
    const north = await cell('A2')
    const current = async () => good(await client.act('fetch', { id, what: 'object', place: table }))
    const command = async (edits: readonly (Readonly<Record<string, unknown>> & { readonly edit: string })[]) => {
      const base = await current()
      return {
        id,
        baseRevision: base.revision,
        request: base.request,
        seen: [base.seen],
        changeId: agent.changeId(),
        edits: [...edits],
      }
    }
    const move = (axis: string, from: number | string, to: number) => ({
      edit: 'setTableLayout',
      table,
      move: { axis, from, to },
    })
    const submitted = good(client.prepare('edit', await command([move('row', 3, 2)])))
    const stale = await command([move('row', 2, 3)])
    const first = good(await submitted.send()),
      again = good(await submitted.send())
    record(
      'retry row move',
      { revision: 2, repeat: 2, same: true },
      {
        revision: first.revision,
        repeat: again.revision,
        same: first.change !== undefined && first.change === again.change,
      },
    )
    const check = async (operation: string, revision: number, blue: string, other: string) => {
      const target = await cell(blue),
        left = await cell(other)
      record(
        operation,
        { revision, target: 'Blue', left: 'North', stable: true },
        {
          revision: (await current()).revision,
          target: target.text,
          left: left.text,
          stable: original.id === target.id && left.id === north.id,
        },
      )
    }
    await check('after row', 2, 'B2', 'A3')
    const conflict = await client.act('edit', stale)
    if (!isRefusal(conflict)) throw Error('Stale row accepted')
    record('refuse stale row', 'changed_since', conflict.refused)
    good(
      await client.act(
        'edit',
        await command([{ edit: 'insertTableColumns', table, before: 2, content: [['Code'], ['S'], ['N']] }]),
      ),
    )
    await check('after insert', 3, 'C2', 'A3')
    const moved = good(await client.act('edit', await command([move('column', original.id, 1)])))
    if (moved.change === undefined) throw Error('Missing column move')
    await check('after column', 4, 'A2', 'B3')
    const invalid = await client.act('edit', await command([move('row', 2, 5)]))
    if (!isRefusal(invalid)) throw Error('Off-grid row accepted')
    record(
      'reject outside table',
      { refused: 'invalid', revision: 4 },
      { refused: invalid.refused, revision: (await current()).revision },
    )
    good(await client.act('undo', { of: [moved.change], changeId: agent.changeId() }))
    await check('undo column', 5, 'C2', 'A3')
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    const basis = good(await viewer.act('fetch', { id, what: 'object', place: table }))
    const blocked = await viewer.act('edit', {
      id,
      baseRevision: basis.revision,
      request: basis.request,
      seen: [basis.seen],
      changeId: person.changeId(),
      edits: [move('row', 2, 3)],
    })
    if (!isRefusal(blocked)) throw Error('Viewer moved rows')
    record(
      'deny viewer move',
      { refused: 'not_allowed', revision: 5 },
      { refused: blocked.refused, revision: (await current()).revision },
    )
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place: table })
    if (!isRefusal(denied)) throw Error('Foreign table disclosed')
    expect(denied.message).not.toMatch(/Blue|North/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('DO29_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W03 T13 moves table axes and checks retained cells through the installed client [cap:DO-29]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(10)
  })
}, 120_000)
it('W03 moves and rereads stable table cells on HTTP and MCP [cap:DO-29]', async () => {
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
