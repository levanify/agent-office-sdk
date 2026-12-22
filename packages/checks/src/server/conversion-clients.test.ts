import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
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
    const source = ['"East|West"|Sales|', 'North|"2"" team"|']
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: source.map((paragraph) => ({ paragraph })) }])
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.addTable' }))
      .operations?.[0]
    const schema = JSON.stringify(info?.schema ?? {})
    record(
      'discover conversion',
      ['allowed', true, true, true],
      [info?.permission, schema.includes('"toTable"'), schema.includes('"toText"'), schema.includes('"pipe"')],
    )
    const read = async (place: string, who = client) => good(await who.act('fetch', { id, what: 'object', place }))
    const value = async (place: string, who = client) => (await read(place, who)).objects?.[0]?.text
    const command = async (
      place: string,
      edits: readonly (Readonly<Record<string, unknown>> & { readonly edit: string })[],
    ) => {
      const base = await read(place)
      return {
        id,
        exactRevision: true,
        baseRevision: base.revision,
        request: base.request,
        seen: [base.seen],
        changeId: agent.changeId(),
        edits: [...edits],
      }
    }
    const grid = {
      edit: 'addTable',
      convert: { direction: 'toTable', from: 'paragraph 1', through: 'paragraph 2', delimiter: 'pipe' },
    }
    const text = { edit: 'addTable', convert: { direction: 'toText', table, delimiter: 'pipe' } }
    const stale = await command('paragraph 1', [grid])
    const request = good(client.prepare('edit', await command('paragraph 1', [grid])))
    const one = good(await request.send()),
      twice = good(await request.send())
    if (one.change === undefined) throw Error('Missing conversion')
    record('retry conversion', [2, 2, true], [one.revision, twice.revision, one.change === twice.change])
    record(
      'quoted grid',
      ['East|West', '2" team', ''],
      [await value('table 1 A1'), await value('table 1 B2'), await value('table 1 C2')],
    )
    const reject = async (operation: string, reason: string, payload: typeof stale, who = client) => {
      const reply = await who.act('edit', payload)
      record(operation, reason, isRefusal(reply) ? reply.refused : 'accepted')
    }
    await reject('reject stale', 'changed_since', stale)
    await reject(
      'reject overlapping',
      'invalid',
      await command(table, [
        { edit: 'setText', at: 'table 1 B2', text: 'changed' },
        { ...grid, convert: { ...grid.convert, from: table } },
      ]),
    )
    record('atomic rollback', [2, '2" team'], [(await read(table)).revision, await value('table 1 B2')])
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    const basis = await read(table, viewer)
    record('viewer blank', '', await value('table 1 C1', viewer))
    await reject(
      'deny viewer write',
      'not_allowed',
      { ...(await command(table, [text])), request: basis.request, seen: [basis.seen], changeId: person.changeId() },
      viewer,
    )
    const back = good(await client.act('edit', await command(table, [text])))
    if (back.change === undefined) throw Error('Missing restored text')
    record('delimited result', [3, ...source], [back.revision, await value('paragraph 1'), await value('paragraph 2')])
    good(await client.act('undo', { of: [back.change], changeId: agent.changeId() }))
    record(
      'undo text',
      [4, 'East|West', ''],
      [(await read(table)).revision, await value('table 1 A1'), await value('table 1 C1')],
    )
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place: table })
    if (!isRefusal(denied)) throw Error('Foreign table disclosed')
    expect(denied.message).not.toMatch(/Sales|North/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('DO36_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W03 T13 converts text and tables through the installed client [cap:DO-36]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(11)
  })
}, 120_000)
it('W03 compares quoted boundaries and conversion permissions on HTTP and MCP [cap:DO-36]', async () => {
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
