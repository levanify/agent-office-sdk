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

    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Review: ' }, { paragraph: 'Other' }] },
    ])
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.control' }))
      .operations?.[0]
    record(
      'discover control',
      ['allowed', true, true, true],
      [
        info?.permission,
        ...['options', 'selected', 'status'].map((name) =>
          JSON.stringify(info?.schema ?? {}).includes('"' + name + '"'),
        ),
      ],
    )
    const inspect = async (who = client) => {
      const entry = good(await who.act('fetch', { id, what: 'object', place: 'paragraph 1' })).objects?.[0]
      return [entry?.text, entry?.documentControl ?? null]
    }
    const command = async (
      edits: readonly (Readonly<Record<string, unknown>> & { readonly edit: string })[],
      who = client,
    ) => {
      const base = good(await who.act('fetch', { id, what: 'outline' }))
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

    const options = [
      { value: 'todo', label: 'To review' },
      { value: 'ok', label: 'Approved' },
      { value: 'hold', label: 'Private hold' },
    ]
    const choose = (selected: string | null) => ({ edit: 'control', at: 'paragraph 1', selected })
    const initial = { ...choose('todo'), options, status: true }
    const insert = good(client.prepare('edit', await command([initial])))
    const first = good(await insert.send()),
      again = good(await insert.send())
    if (first.change === undefined) throw Error('Missing change')
    record('retry insertion', [2, 2, true], [first.revision, again.revision, first.change === again.change])
    const before = ['Review: To review', { options, selected: 'todo', status: true }],
      after = ['Review: Approved', { options, selected: 'ok', status: true }]
    record('created status', before, await inspect())
    const stale = await command([choose('hold')])
    const moved = good(await client.act('edit', await command([choose('ok')])))
    if (moved.change === undefined) throw Error('Missing revision')
    record('select by value', after, await inspect())
    const reject = async (operation: string, reason: string, payload: typeof stale, who = client) => {
      const reply = await who.act('edit', payload)
      record(operation, reason, isRefusal(reply) ? reply.refused : 'accepted')
    }

    await reject('stale value', 'changed_since', stale)
    await reject('outside set', 'invalid', await command([choose('hold'), choose('missing')]))
    await reject('reject display label', 'invalid', await command([choose('Approved')]))
    record('atomic rollback', after, await inspect())
    good(await client.act('undo', { of: [moved.change], changeId: agent.changeId() }))
    record('undo selection', before, await inspect())
    good(await client.act('edit', await command([choose('ok')])))
    record('reapply selection', after, await inspect())
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    record('viewer label only', ['Review: Approved', null], await inspect(viewer))
    await reject(
      'viewer cannot choose',
      'not_allowed',
      { ...(await command([choose('todo')], viewer)), changeId: person.changeId() },
      viewer,
    )
    good(await client.act('edit', await command([choose(null)])))
    record('keep words', ['Review: Approved', null], await inspect())
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place: 'paragraph 1' })
    if (!isRefusal(denied)) throw Error('Foreign status disclosed')
    expect(denied.message).not.toMatch(/Review|Approved|Private hold/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('DO52_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W01 T13 selects and inspects Word statuses through the installed client [cap:CMD-DOCUMENT-CONTROL] [cap:DO-52]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(14)
  })
}, 120_000)
it('W01 compares Word dropdown labels, invalid choices and viewer visibility on HTTP and MCP [cap:CMD-DOCUMENT-CONTROL] [cap:DO-52]', async () => {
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
