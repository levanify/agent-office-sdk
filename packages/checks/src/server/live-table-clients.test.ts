import { OfficePackage } from '@office/ooxml'
import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { given, importCopy, openFiles, sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (agent: Caller, origin: string) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', connect: Connect) {
  const files = await openFiles()
  try {
    const { boss, origin } = files
    const agent = await agentOf(files.mia)
    const client = connect(agent, origin)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Seasonal figures', in: files.acme.shared }))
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
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'North sales increased' }] }])
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.addTable' }))
      .operations?.[0]
    const schema = JSON.stringify(info?.schema ?? {})
    record(
      'discover live range',
      ['allowed', true, true, true],
      [
        info?.permission,
        schema.includes('"range"'),
        schema.includes('"artifact"'),
        schema.includes('"sourceRevision"'),
      ],
    )
    const read = async (place: string, who = client) => good(await who.act('fetch', { id, what: 'object', place }))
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
    const range = 'Sheet1!A1:B2',
      table = 'table 1 B2'
    const model = await sheetWith(
      boss,
      'Active market',
      [
        ['Input', 31],
        ['Twice', '=B1*2'],
      ],
      files.acme.shared,
    )
    const source = async () => good(await client.act('fetch', { id: model, what: 'content', place: range }))
    const review = await source()
    record(
      'inspect formula range',
      [
        ['Input', 31],
        ['Twice', 62],
      ],
      review.cells?.map((row) => row.map((c) => c.value)),
    )
    const add = (sourceRevision: number, artifact = model) => ({
      edit: 'addTable',
      where: 'end',
      source: { artifact, range, sourceRevision },
    })
    const action = good(client.prepare('edit', await command('paragraph 1', [add(review.revision)])))
    const write = good(await action.send()),
      retry = good(await action.send())
    record(
      'insert once',
      [2, 2, true],
      [write.revision, retry.revision, write.change !== undefined && write.change === retry.change],
    )
    const value = async (who = client, file = id) =>
      good(await who.act('fetch', { id: file, what: 'object', place: table })).objects?.[0]?.text
    const trace = async (asClient = client) => good(await asClient.act('fetch', { id, what: 'trace' })).sources ?? []
    const links = (await trace()).flatMap((s) => (s.link === undefined ? [] : [s.link]))
    record('linked result', ['62', 4], [await value(), new Set(links).size])
    const refresh = (revision: number) => ({
      edit: 'updateLinks',
      links,
      sourceRevisions: [{ artifact: model, revision }],
    })
    const stale = await command(table, [refresh(review.revision)])
    const child = good(
      await client.act('edit', {
        id: model,
        baseRevision: review.revision,
        seen: [review.seen],
        request: review.request,
        changeId: agent.changeId(),
        exactRevision: true,
        edits: [{ edit: 'setCells', at: 'Sheet1!B1', values: [[57]] }],
      }),
    )
    if (child.change === undefined) throw Error('No spreadsheet change')
    const current = await source()
    record(
      'independent recalculation',
      [57, 114, '62'],
      [current.cells?.[0]?.[1]?.value, current.cells?.[1]?.[1]?.value, await value()],
    )
    const reject = async (operation: string, reason: string, payload: typeof stale, who = client) => {
      const reply = await who.act('edit', payload)
      if (!isRefusal(reply)) throw Error(operation + ' unexpectedly succeeded')
      record(operation, reason, reply.refused)
      return reply.message
    }
    await reject('reject stale refresh', 'invalid', stale)
    await reject('reject stale insertion', 'invalid', await command(table, [add(review.revision)]))
    const update = await command(table, [refresh(current.revision)])
    const changed = good(await client.act('edit', update))
    if (changed.change === undefined) throw Error('No document change')
    record('update reviewed document', [3, '114'], [changed.revision, await value()])
    await reject('reject stale document', 'changed_since', { ...update, changeId: agent.changeId() })
    const bytes = await given(boss, id),
      content = OfficePackage.open(bytes).text('word/document.xml') ?? ''
    const copy = await importCopy(boss, id, 'docx', bytes, files.acme.shared)
    record(
      'Word copy',
      [4, true, '114'],
      [content.match(/office:l_/g)?.length, content.includes('>114<'), await value(client, copy)],
    )
    good(await client.act('undo', { of: [child.change], changeId: agent.changeId() }))
    record('undo spreadsheet only', [62, '114'], [(await source()).cells?.[1]?.[1]?.value, await value()])
    good(await client.act('undo', { of: [changed.change], changeId: agent.changeId() }))
    record('undo document only', [62, '62'], [(await source()).cells?.[1]?.[1]?.value, await value()])
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin),
      basis = await read(table, viewer)
    record('viewer reads table', '62', await value(viewer))
    await reject(
      'deny viewer',
      'not_allowed',
      {
        ...(await command(table, [add(review.revision)])),
        request: basis.request,
        seen: [basis.seen],
        changeId: person.changeId(),
      },
      viewer,
    )
    const outside = await company(files.office, 'outside')
    const outsider = connect(await agentOf(outside.boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place: table })
    if (!isRefusal(denied)) throw Error('Foreign document disclosed')
    record('deny unrelated reader', 'not_found', denied.refused)
    const other = await sheetWith(outside.boss, 'Northern zone', [['Restricted', 77532]], outside.shared)
    expect(
      await reject('unrelated source', 'invalid', await command(table, [add(review.revision, other)])),
    ).not.toMatch(/Northern zone|77532|Restricted/)
    await boss.approve(await boss.do('share', { id: model, change: { kind: 'restrict', on: true } }))
    await boss.edit(model, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[93012]] }])
    const hidden = await reject('revoke source', 'invalid', await command(table, [refresh(current.revision)]))
    expect(hidden).not.toMatch(/revision changed|93012|186024|Active market/)
    record('private model masked', ['62', false], [await value(), JSON.stringify(await trace()).includes('93012')])
    const remove = await boss.do('delete', { id: model })
    if (remove['status'] !== 'done') good(await boss.approve(remove))
    await reject('deleted source', 'invalid', await command(table, [refresh(current.revision)]))
    const owner = connect(await agentOf(boss), origin)
    const masked = (await trace()).filter((s) => s.link !== undefined)
    record(
      'hide inaccessible link details',
      [4, true, false],
      [
        masked.length,
        masked.every((s) => s.state === 'not_visible_to_you' && s.id === undefined && s.now === undefined),
        /93012|186024|Active market/.test(JSON.stringify(masked)),
      ],
    )
    const missing = (await trace(owner)).filter((s) => s.link !== undefined)
    record(
      'mask deleted values and retain missing links',
      ['[number missing]', 4, true],
      [await value(), missing.length, missing.every((s) => s.state === 'gone' && s.value === undefined)],
    )
    process.stdout.write('DO42_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W01 L01 T13 updates a live table and recalculates its child through the installed client [cap:DO-42]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(21)
  })
}, 120_000)
it('W01 L01 compares live Word tables and permissions on HTTP and MCP [cap:DO-42]', async () => {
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
