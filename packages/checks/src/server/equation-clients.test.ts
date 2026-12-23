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
    const id = idIn(await boss.do('create', { type: 'document', title: 'Workflow', in: files.acme.shared }))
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

    const place = 'paragraph 1'
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.equation' }))
      .operations?.[0]
    const schema = JSON.stringify(info?.schema ?? {})
    record(
      'discover equation',
      ['allowed', true, true, true],
      [info?.permission, schema.includes('"expression"'), schema.includes('"index"'), schema.includes('"mathStyle"')],
    )
    const read = async (who = client) => good(await who.act('fetch', { id, what: 'object', place }))
    const observe = async (who = client) => {
      const value = await read(who)
      return [
        value.revision,
        ...(value.objects?.[0]?.equations ?? []).map((row) => [row.index, row.offset, row.expression, row.mathStyle]),
      ]
    }
    const command = async (edits: readonly (Readonly<Record<string, unknown>> & { readonly edit: string })[]) => {
      const base = await read()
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
    const edit = { edit: 'equation', at: place }
    const expression = '\\frac{x_{i}^{2}}{\\sqrt{\\sqrt[3]{y}}}'
    const editFirst = { ...edit, offset: 5, expression }
    const second = '\\sqrt{a^{2}+b^{2}}'
    const insert = good(client.prepare('edit', await command([editFirst, { ...edit, offset: 6, expression: second }])))
    const first = good(await insert.send()),
      again = good(await insert.send())
    if (first.change === undefined) throw Error('Missing equation edit')
    record('retry both equations', [2, 2, true], [first.revision, again.revision, first.change === again.change])
    const initial = [2, [1, 5, expression, 'inline'], [2, 6, second, 'inline']]
    record('read indexed math after creation', initial, await observe())
    const change = { ...edit, index: 2, expression: '\\frac{z}{\\sqrt{x}}' }
    const stale = await command([change])
    const write = good(await client.act('edit', await command([change])))
    if (write.change === undefined) throw Error('Missing replacement')
    const changed = [3, [1, 5, expression, 'inline'], [2, 6, change.expression, 'inline']]
    record('only the chosen equation changed', changed, await observe())
    const reject = async (operation: string, reason: string, payload: typeof stale, who = client) => {
      const reply = await who.act('edit', payload)
      record(operation, reason, isRefusal(reply) ? reply.refused : 'accepted')
    }
    await reject('stale equation', 'changed_since', stale)
    const remove = { ...edit, index: 1, expression: null }
    await reject('rollback invalid radical', 'invalid', await command([remove, { ...edit, expression: '\\sqrt{}' }]))
    record('unchanged after rejection', changed, await observe())
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin),
      basis = await read(viewer)
    record('visible mathematics for reader', changed, await observe(viewer))
    await reject(
      'deny viewer write',
      'not_allowed',
      { ...(await command([remove])), request: basis.request, seen: [basis.seen], changeId: person.changeId() },
      viewer,
    )
    const removed = good(await client.act('edit', await command([remove])))
    if (removed.change === undefined) throw Error('Missing equation removal')
    record('removed only first equation', [4, [1, 5, change.expression, 'inline']], await observe())
    good(await client.act('undo', { of: [removed.change], changeId: agent.changeId() }))
    record('undo removal', [5, ...changed.slice(1)], await observe())
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place })
    if (!isRefusal(denied)) throw Error('Foreign equation disclosed')
    expect(denied.message).not.toMatch(/sqrt|frac|North/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('DO43_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W04 T13 edits and undoes indexed Word equations through the installed client [cap:CMD-DOCUMENT-EQUATION] [cap:DO-43]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(12)
  })
}, 120_000)
it('W04 compares Word math and permissions on HTTP and MCP [cap:CMD-DOCUMENT-EQUATION] [cap:DO-43]', async () => {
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
