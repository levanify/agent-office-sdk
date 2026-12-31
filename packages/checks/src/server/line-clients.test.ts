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
    const id = idIn(await boss.do('create', { type: 'document', title: 'Line rules', in: files.acme.shared }))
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
    const paragraph = async (place: string) => {
      const answer = good(await client.act('fetch', { id, what: 'object', place }))
      const item = answer.objects?.[0]
      if (!item) throw Error('No paragraph')
      return item
    }
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: ['Cover', 'Annex', 'Aside'].map((paragraph) => ({ paragraph })) },
      { edit: 'insertBreak', kind: 'section', where: { before: 'paragraph 2' } },
    ])
    const target = (await paragraph('paragraph 3')).id
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.setSection' }))
      .operations?.[0]
    const properties = Schema.decodeUnknownSync(
      Schema.Struct({ properties: Schema.Struct({ lineNumbers: Schema.Struct({}) }) }),
    )(info?.schema).properties
    record(
      'discover section rules',
      { permission: 'allowed', configurable: true },
      { permission: info?.permission, configurable: Object.hasOwn(properties, 'lineNumbers') },
    )
    const rule = { start: 7, step: 2, restart: 'section' }
    const command = async (how: Readonly<Record<string, unknown>>) => {
      const answer = good(await client.act('fetch', { id, what: 'outline' }))
      return {
        id,
        baseRevision: answer.revision,
        request: answer.request,
        seen: [answer.seen],
        changeId: agent.changeId(),
        edits: [{ edit: 'setSection', section: 'section 2', ...how }],
      }
    }
    const apply = good(client.prepare('edit', await command({ lineNumbers: rule })))
    const [sent, retry] = [good(await apply.send()), good(await apply.send())]
    record(
      'retry section change',
      { revision: 2, retry: 2, same: true },
      {
        revision: sent.revision,
        retry: retry.revision,
        same: sent.change !== undefined && sent.change === retry.change,
      },
    )
    async function inspect(operation: string, revision: number, suppressed: boolean) {
      const cover = await paragraph('paragraph 1'),
        annex = await paragraph('paragraph 2'),
        aside = await paragraph(target)
      record(
        operation,
        { revision, cover: null, annex: { ...rule, suppressed: false }, aside: { ...rule, suppressed }, stable: true },
        {
          revision: good(await client.act('fetch', { id, what: 'outline' })).revision,
          cover: cover.lineNumbers ?? null,
          annex: annex.lineNumbers,
          aside: aside.lineNumbers,
          stable: aside.id === target && aside.text === 'Aside',
        },
      )
    }
    await inspect('scope to annex', 2, false)
    const base = good(await client.act('fetch', { id, what: 'object', place: target }))
    const suppressed = good(
      await client.act('edit', {
        id,
        baseRevision: base.revision,
        request: base.request,
        seen: [base.seen],
        changeId: agent.changeId(),
        edits: [{ edit: 'setParagraphStyle', at: target, style: { suppressLineNumbers: true } }],
      }),
    )
    if (suppressed.change === undefined) throw Error('No paragraph change')
    await inspect('exclude one paragraph', 3, true)
    const invalid = await client.act('edit', await command({ lineNumbers: { ...rule, step: 0 } }))
    if (!isRefusal(invalid)) throw Error('Accepted zero step')
    record(
      'reject zero step',
      { refused: 'invalid', revision: 3 },
      { refused: invalid.refused, revision: good(await client.act('fetch', { id, what: 'outline' })).revision },
    )
    good(await client.act('undo', { of: [suppressed.change], changeId: agent.changeId() }))
    await inspect('undo suppression', 4, false)
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    const basis = good(await viewer.act('fetch', { id, what: 'outline' }))
    const blocked = await viewer.act('edit', {
      id,
      baseRevision: basis.revision,
      request: basis.request,
      seen: [basis.seen],
      changeId: person.changeId(),
      edits: [{ edit: 'setSection', section: 'all', lineNumbers: null }],
    })
    if (!isRefusal(blocked)) throw Error('Viewer removed numbers')
    record(
      'deny viewer removal',
      { refused: 'not_allowed', revision: 4 },
      { refused: blocked.refused, revision: good(await client.act('fetch', { id, what: 'outline' })).revision },
    )
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place: target })
    if (!isRefusal(denied)) throw Error('Foreign line settings disclosed')
    expect(denied.message).not.toMatch(/Aside|Annex/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('DO25_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W04 T13 sets section line counts and suppresses a paragraph through the installed client [cap:DO-25]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(8)
  })
}, 120_000)
it('W04 sets the annex rule and undoes suppression on HTTP and MCP [cap:DO-25]', async () => {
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
