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
      ['Area', 'Sales'],
      ['West', '1 200,50'],
      ['North', '1,20'],
      ['East', '12'],
      ['South', '1,2'],
      ['Other', 'N/A'],
      ['Blank', ''],
    ]
    await boss.edit(id, [{ edit: 'addTable', where: 'end', content, headingRows: 1, totalRow: false }])
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.setTableLayout' }))
      .operations?.[0]
    const properties = Schema.decodeUnknownSync(
      Schema.Struct({
        properties: Schema.Struct({
          sort: Schema.Struct({
            properties: Schema.Struct({
              locale: Schema.Struct({ enum: Schema.Array(Schema.String) }),
              columns: Schema.Struct({ type: Schema.String }),
            }),
          }),
        }),
      }),
    )(info?.schema).properties.sort.properties
    record(
      'discover sort',
      ['allowed', 'array', 'en-US', 'de-DE', 'fr-FR'],
      [info?.permission, properties.columns.type, ...properties.locale.enum],
    )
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

    const retained = await inspect(table + ' A2')
    const order = async () => Promise.all(content.map(async (_, i) => (await inspect(table + ' A' + (i + 1))).text))
    const sort = (direction: string, type = 'auto') => ({
      edit: 'setTableLayout',
      table,
      sort: { locale: 'fr-FR', columns: [{ column: 2, direction, type }] },
    })
    const key = good(client.prepare('edit', await command([sort('ascending')])))
    const stale = await command([sort('descending')])
    const first = good(await key.send()),
      again = good(await key.send())
    if (first.change === undefined) throw Error('Missing sort change')
    record('retry sort', [2, 2, true], [first.revision, again.revision, first.change === again.change])
    record('sort and retain ties', ['Area', 'North', 'South', 'East', 'West', 'Other', 'Blank'], await order())
    record(
      'follow identity',
      ['West', 'table 1 A5', true],
      [
        (await inspect(retained.id)).text,
        (await inspect(retained.id)).place,
        (await inspect(table + ' A5')).id === retained.id,
      ],
    )
    const deniedEdit = async (operation: string, reason: string, input: typeof stale, who = client) => {
      const result = await who.act('edit', input)
      record(operation, reason, isRefusal(result) ? result.refused : 'accepted')
    }

    await deniedEdit('reject stale', 'changed_since', stale)
    await deniedEdit(
      'number only rollback',
      'invalid',
      await command([{ edit: 'setText', at: retained.id, text: 'Discard' }, sort('descending', 'number')]),
    )
    record('unchanged after rollback', [2, 'West'], [(await current()).revision, (await inspect(retained.id)).text])
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    const basis = good(await viewer.act('fetch', { id, what: 'object', place: table }))
    await deniedEdit(
      'deny viewer sort',
      'not_allowed',
      {
        ...(await command([sort('descending')])),
        request: basis.request,
        seen: [basis.seen],
        changeId: person.changeId(),
      },
      viewer,
    )
    good(await client.act('undo', { of: [first.change], changeId: agent.changeId() }))
    record('undo', ['Area', 'West', 'North', 'East', 'South', 'Other', 'Blank'], await order())
    good(await client.act('edit', await command([sort('descending')])))
    record('descending', ['Area', 'West', 'East', 'North', 'South', 'Other', 'Blank'], await order())
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place: table })
    if (!isRefusal(denied)) throw Error('Foreign table disclosed')
    expect(denied.message).not.toMatch(/Sales|West/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('DO34_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W03 T13 sorts a French sales column through the installed client [cap:DO-34]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(11)
  })
}, 120_000)
it('W03 compares sorted rows and rollback on HTTP and MCP [cap:DO-34]', async () => {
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
