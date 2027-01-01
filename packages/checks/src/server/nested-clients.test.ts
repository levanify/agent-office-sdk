import { readAs, actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { Result, Schema } from 'effect'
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
    await boss.edit(id, [
      { edit: 'addTable', where: 'end', content: [['West', 'Sales']], headingRows: 0, totalRow: false },
    ])
    const host = table + ' B1',
      inner = host + ' table 1'
    const inspect = async (place: string) => {
      const item = good(await client.act('fetch', { id, what: 'object', place })).objects?.[0]
      if (item === undefined) throw Error('Missing ' + place)
      return item
    }
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.addTable' }))
      .operations?.[0]
    const { properties } = Schema.decodeUnknownSync(
      Schema.Struct({
        anyOf: Schema.TupleWithRest(
          Schema.Tuple([
            Schema.Struct({
              properties: Schema.Struct({ where: Schema.Struct({ anyOf: Schema.Array(Schema.Unknown) }) }),
            }),
          ]),
          [Schema.Unknown],
        ),
      }),
    )(info?.schema).anyOf[0]
    const nested = Schema.Struct({ properties: Schema.Struct({ inside: Schema.Struct({ type: Schema.String }) }) })
    const fields = properties.where.anyOf.flatMap((member) => {
      const candidate = readAs(nested, member)
      return Result.isSuccess(candidate) ? [candidate.success.properties.inside.type] : []
    })
    record('discover inside', ['allowed', 'string'], [info?.permission, ...fields])
    const owner = await inspect(host)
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

    const add = (inside: string) => ({
      edit: 'addTable',
      where: { inside },
      content: [['Sales', 'Costs']],
      headingRows: 0,
      totalRow: false,
    })
    const submitted = good(client.prepare('edit', await command([add(owner.id)])))
    const stale = await command([add(host)])
    const first = good(await submitted.send()),
      again = good(await submitted.send())
    record(
      'retry append',
      [2, 2, true],
      [first.revision, again.revision, first.change !== undefined && first.change === again.change],
    )
    const target = await inspect(inner + ' B1')
    const innerId = (await inspect(inner)).id
    record(
      'inner cell',
      ['Costs', 'table 1 B1 table 1 B1', true],
      [target.text, target.place, target.documentCell?.table === innerId],
    )
    const deniedEdit = async (operation: string, reason: string, input: typeof stale, who = client) => {
      const result = await who.act('edit', input)
      record(operation, reason, isRefusal(result) ? result.refused : 'accepted')
    }
    await deniedEdit('stale placement', 'changed_since', stale)
    await deniedEdit('invalid sibling rollback', 'invalid', await command([add(host), add(inner)]))
    const absent = await client.act('fetch', { id, what: 'object', place: host + ' table 2' })
    record(
      'still one grid',
      ['invalid', 2],
      [isRefusal(absent) ? absent.refused : 'accepted', (await current()).revision],
    )
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    const basis = good(await viewer.act('fetch', { id, what: 'object', place: table }))
    await deniedEdit(
      'viewer append',
      'not_allowed',
      { ...(await command([add(host)])), request: basis.request, seen: [basis.seen], changeId: person.changeId() },
      viewer,
    )
    const edit = await command([
      { edit: 'setText', at: target.id, text: 'New' },
      { edit: 'insertTableRows', table: inner, before: 1, count: 1 },
    ])
    const moved = good(await client.act('edit', edit))
    if (moved.change === undefined) throw Error('Missing nested change')
    const currentCell = await inspect(target.id)
    record(
      'edit and shift',
      [3, 'New', 'table 1 B1 table 1 B2', true],
      [moved.revision, currentCell.text, currentCell.place, (await inspect(inner + ' B2')).id === target.id],
    )
    record(
      'outer untouched',
      ['West', 'Sales', true],
      [
        (await inspect(table + ' A1')).text,
        (await inspect(host + ' paragraph 1')).text,
        (await inspect(host)).id === owner.id,
      ],
    )
    good(await client.act('undo', { of: [moved.change], changeId: agent.changeId() }))
    const restored = await inspect(inner + ' B1')
    record(
      'undo restructure',
      [4, 'Costs', true],
      [(await current()).revision, restored.text, restored.id === target.id],
    )
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place: inner })
    if (!isRefusal(denied)) throw Error('Foreign table disclosed')
    expect(denied.message).not.toMatch(/Sales|Costs/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('DO33_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W03 T13 makes and edits a nested table through the installed client [cap:DO-33]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(11)
  })
}, 120_000)
it('W03 compares inner table structure and rollback on HTTP and MCP [cap:DO-33]', async () => {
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
