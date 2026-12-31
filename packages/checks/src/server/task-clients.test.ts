import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { askMcp, overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (agent: Caller, origin: string) => OfficeActionClient
const checkbox = Schema.Struct({
  properties: Schema.Struct({ checked: Schema.Struct({ type: Schema.Literal('boolean') }) }),
})
async function compare(surface: 'sdk' | 'http' | 'mcp', connect: Connect) {
  const files = await openFiles()
  try {
    const { boss, origin } = files
    const agent = await agentOf(boss)
    const client = connect(agent, origin)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Tasks', in: files.acme.shared }))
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
    const family = ['paragraph 1', 'paragraph 2', 'paragraph 3']
    await boss.edit(id, [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: ['Review', 'Confirm', 'Confirm', 'Notes'].map((paragraph) => ({ paragraph })),
      },
      { edit: 'setList', paragraphs: family, list: { numbers: '1.1.1' } },
      { edit: 'setList', paragraphs: family.slice(1), level: 2 },
      { edit: 'setList', paragraphs: ['paragraph 2'], checked: false },
      { edit: 'setList', paragraphs: ['paragraph 3'], checked: false },
    ])
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.setList' }))
    const [edit] = info.operations ?? []
    record(
      'discover completion',
      { permission: 'allowed', checked: 'boolean' },
      {
        permission: edit?.permission,
        checked: Schema.decodeUnknownSync(checkbox)(edit?.schema).properties.checked.type,
      },
    )
    const read = async (place: string, who = client) => {
      const reply = good(await who.act('fetch', { id, what: 'object', place }))
      const item = reply.objects?.[0]
      if (item === undefined) throw Error('Missing paragraph')
      return { reply, item }
    }
    const { item: parent } = await read('paragraph 1')
    const { item: first } = await read('paragraph 2')
    const { reply: base, item: second } = await read('paragraph 3')
    expect(new Set([parent.id, first.id, second.id]).size).toBe(3)
    const status = (item: typeof second) => ({ text: item.text, label: item.task?.label, checked: item.task?.checked })
    const todo = { text: '☐Confirm', label: 'Confirm', checked: false },
      done = { text: '☒Confirm', label: 'Confirm', checked: true }
    record('read duplicate siblings', [todo, todo], [status(first), status(second)])
    const command = (look: typeof base, who: Caller, checked: boolean) => ({
      id,
      request: look.request,
      seen: [look.seen],
      changeId: who.changeId(),
      baseRevision: look.revision,
      exactRevision: true,
      edits: [{ edit: 'setList', paragraphs: [second.id], checked }],
    })
    const toggle = good(client.prepare('edit', command(base, agent, true)))
    const applied = good(await toggle.send())
    const repeated = good(await toggle.send())
    record(
      'retry completion',
      { revision: 2, repeat: 2, sameChange: true },
      {
        revision: applied.revision,
        repeat: repeated.revision,
        sameChange: applied.change !== undefined && applied.change === repeated.change,
      },
    )
    const stale = await client.act('edit', command(base, agent, false))
    if (!isRefusal(stale)) throw Error('Stale completion succeeded')
    record('refuse stale edit', 'changed_since', stale.refused)
    const { reply: next } = await read(parent.id)
    const moved = good(
      await client.act('edit', {
        id,
        request: next.request,
        seen: [next.seen],
        changeId: agent.changeId(),
        baseRevision: next.revision,
        edits: [{ edit: 'moveBlocks', blocks: [parent.id, first.id, second.id], where: 'end' }],
      }),
    )
    if (moved.change === undefined) throw Error('No move to undo')
    const inspect = async (name: string, offset: number, revision: number) => {
      const left = await read('paragraph ' + (2 + offset))
      const right = await read('paragraph ' + (3 + offset))
      record(
        name,
        { revision, same: true, left: todo, right: done },
        {
          revision: right.reply.revision,
          same: left.item.id === first.id && right.item.id === second.id,
          left: status(left.item),
          right: status(right.item),
        },
      )
    }
    await inspect('move family', 1, 3)
    good(await client.act('undo', { of: [moved.change], changeId: agent.changeId() }))
    await inspect('undo move', 0, 4)
    if (surface === 'mcp') {
      const restricted = await agentOf(boss, true)
      const reply = await askMcp(origin, restricted.key, 'tools/list')
      const list = Schema.decodeUnknownSync(
        Schema.Struct({ result: Schema.Struct({ tools: Schema.Array(Schema.Struct({ name: Schema.String })) }) }),
      )(reply.json)
      expect(list.result.tools.map((t) => t.name)).not.toContain('edit')
    }
    const reader = await agentOf(await joins(files.office, files.acme, 'viewer', 'viewer')),
      viewer = connect(reader, origin)
    const locked = await viewer.act('edit', command((await read(second.id, viewer)).reply, reader, false))
    if (!isRefusal(locked)) throw Error('Viewer changed a task')
    record(
      'deny viewer write',
      { refused: 'not_allowed', revision: 4 },
      { refused: locked.refused, revision: (await read(second.id)).reply.revision },
    )
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place: second.id })
    if (!isRefusal(denied)) throw Error('Foreign task disclosed')
    expect(denied.message).not.toMatch(/Review|Confirm/)
    record('deny other tenant', 'not_found', denied.refused)
    process.stdout.write('DO13_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W02 T13 discovers and completes a subtask with the installed typed client [cap:DO-13]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(8)
  })
}, 120_000)
it('W02 checks the same subtask and undoes a family move over HTTP and MCP [cap:DO-13]', async () => {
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
