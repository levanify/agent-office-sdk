import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (agent: Caller, origin: string) => OfficeActionClient
type Edit = Readonly<Record<string, unknown>> & { readonly edit: string }
const options = [
  { value: 'new', label: 'New' },
  { value: 'ok', label: 'Approved' },
]
const field = (n: number) => ({ at: 'paragraph ' + n, binding: 'review' })
const choose = (n: number, selected: string) => ({ edit: 'control', at: 'paragraph ' + n, selected })
const protect = { edit: 'form', lockMode: 'forms', fields: [field(2), field(3)] }
const unlock = { edit: 'form', lockMode: 'none' }
async function compare(surface: 'sdk' | 'http' | 'mcp', connect: Connect) {
  const files = await openFiles()
  try {
    const { boss, origin, office, acme } = files
    const agent = await agentOf(boss)
    const client = connect(agent, origin)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Request', in: acme.shared }))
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
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: ['Fixed', 'Review: ', 'Copy: ', 'Other: '].map((paragraph) => ({ paragraph })),
      },
    ])
    await boss.edit(
      id,
      [2, 3, 4].map((n) => ({ ...choose(n, 'new'), options })),
    )
    const inspect = async (n: number, who = client) => {
      const entry = good(await who.act('fetch', { id, what: 'object', place: 'paragraph ' + n })).objects?.[0]
      const { selected, binding, access } = entry?.documentControl ?? {}
      return [entry?.text, selected ?? null, binding ?? null, access ?? null]
    }
    const command = async (edits: readonly Edit[], acting = agent, who = client) => {
      const base = good(await who.act('fetch', { id, what: 'outline' }))
      return {
        id,
        exactRevision: true,
        baseRevision: base.revision,
        request: base.request,
        seen: [base.seen],
        changeId: acting.changeId(),
        edits: [...edits],
      }
    }
    const reject = async (operation: string, reason: string, payload: Awaited<ReturnType<typeof command>>) => {
      const reply = await client.act('edit', payload)
      record(operation, reason, isRefusal(reply) ? reply.refused : 'accepted')
    }
    const discover = await client.act('fetch', { id, what: 'capabilities', place: 'document.form' })
    record('hide owner command from agents', true, isRefusal(discover) || (discover.operations ?? []).length === 0)
    await reject('agent cannot protect', 'not_allowed', await command([protect]))
    record('plain dropdown', ['Review: New', 'new', null, null], await inspect(2))
    await boss.edit(id, [protect])
    record('bound field', ['Review: New', 'new', 'review', 'fill'], await inspect(2))
    record('unbound field', ['Other: New', 'new', null, 'fixed'], await inspect(4))
    await reject('fixed words', 'not_allowed', await command([{ edit: 'setText', at: 'paragraph 1', text: 'No' }]))
    await reject('fixed dropdown', 'not_allowed', await command([choose(4, 'ok')]))
    await reject('unlisted value', 'invalid', await command([choose(2, 'missing')]))
    await reject('new options', 'not_allowed', await command([{ ...choose(2, 'ok'), options }]))
    await reject('agent cannot unlock', 'not_allowed', await command([unlock]))
    const stale = await command([choose(2, 'new')])
    const insert = good(client.prepare('edit', await command([choose(2, 'ok')])))
    const first = good(await insert.send()),
      again = good(await insert.send())
    if (first.change === undefined) throw Error('Missing change')
    record('retry response', [true, true], [first.revision === again.revision, first.change === again.change])
    const filled = [
      ['Review: Approved', 'ok', 'review', 'fill'],
      ['Copy: Approved', 'ok', 'review', 'fill'],
    ]
    record('paired response', filled, [await inspect(2), await inspect(3)])
    await reject('stale response', 'changed_since', stale)
    good(await client.act('undo', { of: [first.change], changeId: agent.changeId() }))
    record(
      'undo response',
      [
        ['Review: New', 'new', 'review', 'fill'],
        ['Copy: New', 'new', 'review', 'fill'],
      ],
      [await inspect(2), await inspect(3)],
    )
    const reader = await agentOf(await joins(office, acme, 'reader', 'viewer'))
    record('viewer sees the label only', ['Review: New', null, null, null], await inspect(2, connect(reader, origin)))
    const outsider = connect(await agentOf((await company(office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place: 'paragraph 2' })
    record('deny unrelated read', 'not_found', isRefusal(denied) ? denied.refused : 'accepted')
    const copy = await client.act('create', {
      type: 'document',
      title: 'Copy',
      from: id,
      in: acme.shared,
      changeId: agent.changeId(),
    })
    record('no unlocked copy', 'not_allowed', isRefusal(copy) ? copy.refused : 'accepted')
    await boss.edit(id, [unlock])
    good(await client.act('edit', await command([{ edit: 'setText', at: 'paragraph 1', text: 'Open' }])))
    record('unlocked words', ['Open', null, null, null], await inspect(1))
    process.stdout.write('DO54_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('P10 T13 fills a protected Word form and refuses its fixed content through the installed client [cap:CMD-DOCUMENT-FORM] [cap:DO-54]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(18)
  })
}, 120_000)
it('P10 T13 compares protected form responses, fixed fields and refused management on HTTP and MCP [cap:CMD-DOCUMENT-FORM] [cap:DO-54]', async () => {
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
