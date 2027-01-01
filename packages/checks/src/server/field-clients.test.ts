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
      ['Group', 'Sales'],
      ['North', '3'],
      ['South', '5'],
      ['Total', ''],
    ]
    await boss.edit(id, [{ edit: 'addTable', where: 'end', content, headingRows: 1, totalRow: true }])
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.setTableCells' }))
      .operations?.[0]
    const expression = Schema.decodeUnknownSync(
      Schema.Struct({ properties: Schema.Struct({ expression: Schema.Struct({ description: Schema.String }) }) }),
    )(info?.schema).properties.expression
    record('discover expression', ['allowed', true], [info?.permission, expression.description.includes('=SUM(ABOVE)')])
    const inspect = async (place: string) => {
      const item = good(await client.act('fetch', { id, what: 'object', place })).objects?.[0]
      if (item === undefined) throw Error('Missing ' + place)
      return item
    }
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

    const target = await inspect(table + ' B4')
    const sum = '=SUM(ABOVE)'
    const formula = (expression: string | null) => ({ edit: 'setTableCells', table, cells: 'B4', expression })
    const key = good(client.prepare('edit', await command([formula(sum)])))
    const stale = await command([formula('=AVERAGE(ABOVE)')])
    const first = good(await key.send()),
      again = good(await key.send())
    if (first.change === undefined) throw Error('Missing formula change')
    record('retry field', [2, 2, true], [first.revision, again.revision, first.change === again.change])
    const check = async (operation: string, revision: number, address: string, text: string) => {
      const cell = await inspect(target.id)
      record(
        operation,
        [revision, address, text, sum, true],
        [(await current()).revision, cell.place, cell.text, cell.documentCell?.expression, cell.id === target.id],
      )
    }
    await check('original total', 2, 'table 1 B4', '8')
    const deniedEdit = async (operation: string, reason: string, input: typeof stale, who = client) => {
      const result = await who.act('edit', input)
      record(operation, reason, isRefusal(result) ? result.refused : 'accepted')
    }

    await deniedEdit('reject stale', 'changed_since', stale)
    await deniedEdit(
      'reject external',
      'invalid',
      await command([{ edit: 'setText', at: table + ' B2', text: '0' }, formula('=[Remote]!A1')]),
    )
    await deniedEdit('reject circular', 'invalid', await command([formula('=B4+1')]))
    record('rollback', [2, '3'], [(await current()).revision, (await inspect(table + ' B2')).text])
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    const basis = good(await viewer.act('fetch', { id, what: 'object', place: table }))
    const field = good(await viewer.act('fetch', { id, what: 'object', place: table + ' B4' })).objects?.[0]
    record('viewer total', ['8', sum], [field?.text, field?.documentCell?.expression])
    await deniedEdit(
      'deny viewer write',
      'not_allowed',
      { ...(await command([formula(null)])), request: basis.request, seen: [basis.seen], changeId: person.changeId() },
      viewer,
    )
    const added = good(
      await client.act(
        'edit',
        await command([{ edit: 'insertTableRows', table, before: 4, content: [['East', '12']] }]),
      ),
    )
    if (added.change === undefined) throw Error('Missing row')
    await check('moved total', 3, 'table 1 B5', '20')
    good(await client.act('undo', { of: [added.change], changeId: agent.changeId() }))
    await check('undo row', 4, 'table 1 B4', '8')
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place: table })
    if (!isRefusal(denied)) throw Error('Foreign table disclosed')
    expect(denied.message).not.toMatch(/Sales|North/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('DO35_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W03 T13 calculates a Word field through the installed client [cap:DO-35]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(12)
  })
}, 120_000)
it('W03 compares moving totals and field permissions on HTTP and MCP [cap:DO-35]', async () => {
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
