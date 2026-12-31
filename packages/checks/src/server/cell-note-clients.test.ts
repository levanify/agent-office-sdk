import { taking, actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { joinedTypes } from '@office/server'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

const cell = 'Sheet1!A1'
const text = 'Price before freight'
const note = taking({ edit: Schema.Literal('setNote'), cell: Schema.String, text: Schema.String })
const identity = Schema.Struct({
  id: Schema.String.check(Schema.isMinLength(1)),
  place: Schema.Literal(cell),
  cell: Schema.Struct({ value: Schema.Finite, note: Schema.optional(Schema.String) }),
})
type Connect = (who: Caller) => OfficeActionClient
type Observation = {
  readonly surface: string
  readonly operation: string
  readonly expected: unknown
  readonly actual: unknown
}

async function compare(surface: 'sdk' | 'http' | 'mcp', connect: (origin: string) => Connect) {
  const types = await joinedTypes(new URL('../../../draw/fonts/', import.meta.url))
  const place = await makePlace()
  let office = openOffice(place, { types })
  try {
    const { port } = await office.listen({ port: 0 })
    const origin = 'http://127.0.0.1:' + port
    const client = connect(origin)
    const team = await company(office, 'acme')
    const editor = await joins(office, team, 'clara', 'editor')
    const writer = await agentOf(editor)
    const sdk = client(writer)
    const id = await sheetWith(team.boss, 'Costs', [[37, 82]], team.shared)
    await team.boss.edit(id, [{ edit: 'addComment', at: 'Sheet1!B1', text: 'Review taxes' }])
    const rows: Observation[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual, operation).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const detail = { id, what: 'capabilities', place: 'spreadsheet.setNote' } as const
    const ask = { id, what: 'object', place: cell } as const
    const discover = good(await sdk.act('fetch', detail))
    const command = discover.operations?.[0]
    if (command === undefined || discover.operations?.length !== 1) throw Error('Expected one note command')
    const example = Schema.decodeUnknownSync(note)(command.example)
    const schema = Schema.decodeUnknownSync(
      Schema.Struct({
        required: Schema.Array(Schema.String),
        properties: Schema.Struct({ cell: Schema.Struct({}), text: Schema.Struct({}) }),
      }),
    )(command.schema)
    expect(command.does).toContain('addComment')
    record(
      'discover note command',
      {
        id: 'spreadsheet.setNote',
        action: 'edit',
        version: 1,
        role: 'editor',
        permission: 'allowed',
        fields: ['cell', 'text'],
        example: { edit: 'setNote', cell: 'Revenue!C12', text: 'Includes the new region' },
      },
      {
        id: command.id,
        action: command.action,
        version: command.version,
        role: command.role,
        permission: command.permission,
        fields: schema.required.toSorted(),
        example,
      },
    )
    const before = good(await sdk.act('fetch', ask))
    const [initial] = Schema.decodeUnknownSync(Schema.Tuple([identity]))(before.objects)
    record('inspect before adding', { revision: 2, value: 37 }, { revision: before.revision, ...initial.cell })
    const basis = (changeId: string, read: typeof before) => ({
      id,
      baseRevision: read.revision,
      request: read.request,
      seen: [read.seen],
      changeId,
    })
    const proposal = { ...basis(writer.changeId(), before), edits: [{ ...example, cell, text }] }
    const pending = good(sdk.prepare('edit', proposal))
    const first = good(await pending.send())
    const change = idIn(first, 'change')
    const retry = good(await pending.send())
    record('acknowledge one change on retry', [3, 3, true], [first.revision, retry.revision, retry.change === change])
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office))
    const connected = client(back)
    const current = async (operation: string, revision: number, expected: string | null) => {
      const reply = good(await connected.act('fetch', ask))
      const [item] = Schema.decodeUnknownSync(Schema.Tuple([identity]))(reply.objects)
      record(
        operation,
        { revision, sameCell: true, value: 37, note: expected },
        {
          revision: reply.revision,
          sameCell: initial.id === item.id,
          value: item.cell.value,
          note: item.cell.note ?? null,
        },
      )
      return reply
    }
    await current('reopen after server restart', 3, text)
    const history = good(await connected.act('fetch', { id, what: 'history' }))
    record(
      'persist a single note change',
      [3, 2, 1],
      history.changes?.map((item) => item.revision),
    )
    expect(history.changes?.[0]?.id).toBe(change)
    const refusal = (operation: string, expected: string, answer: unknown) => {
      if (!isRefusal(answer)) throw Error(operation + ' was accepted')
      expect(JSON.stringify(answer)).not.toContain(text)
      record(operation, expected, answer.refused)
    }
    const send = async (edits: readonly { readonly edit: string; readonly [key: string]: unknown }[]) => {
      const read = good(await connected.act('fetch', ask))
      return connected.act('edit', { ...basis(back.changeId(), read), edits: [...edits] })
    }
    const set = (value: string | null) => ({ ...example, cell, text: value })
    for (const role of ['commenter', 'viewer']) {
      const restricted = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const limited = client(restricted)
      const permissions = good(await limited.act('fetch', detail))
      const read = good(await limited.act('fetch', ask))
      expect(JSON.stringify(read)).not.toContain(text)
      const [hidden] = Schema.decodeUnknownSync(Schema.Tuple([identity]))(read.objects)
      record(
        role + ' note visibility',
        { permission: 'denied', cell: { value: 37 } },
        { permission: permissions.operations?.[0]?.permission, cell: hidden.cell },
      )
      refusal(
        role + ' removal',
        'not_allowed',
        await limited.act('edit', { ...basis(restricted.changeId(), read), edits: [set(null)] }),
      )
    }
    const outsider = client(await agentOf((await company(office, 'other')).boss))
    refusal('other organization inspection', 'not_found', await outsider.act('fetch', ask))
    refusal('other organization discovery', 'not_found', await outsider.act('fetch', detail))
    refusal('missing note text', 'invalid', await send([{ edit: example.edit, cell }]))
    refusal('malformed note text', 'invalid', await send([{ edit: example.edit, cell, text: 32 }]))
    refusal('empty note text', 'invalid', await send([set('')]))
    refusal('oversized note text', 'invalid', await send([set('x'.repeat(32_001))]))
    refusal('discussion on noted cell', 'in_the_way', await send([{ edit: 'addComment', at: cell, text: 'Discuss' }]))
    refusal(
      'atomic update including a discussion cell',
      'in_the_way',
      await send([set('Wrong'), { ...set('Bad target'), cell: 'Sheet1!B1' }]),
    )
    const stale = await current('all refused edits leave the note intact', 3, text)
    await team.boss.on(office).edit(id, [set('Price after freight')])
    refusal(
      'concurrent replacement',
      'changed_since',
      await connected.act('edit', { ...basis(back.changeId(), stale), exactRevision: true, edits: [set('Stale')] }),
    )
    await current('keep the concurrent replacement', 4, 'Price after freight')
    const removed = good(await send([set(null)]))
    await current('remove without changing the cell', 5, null)
    const undo = good(await connected.act('undo', { of: [idIn(removed, 'change')], changeId: back.changeId() }))
    await current('undo removal', 6, 'Price after freight')
    good(await connected.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await current('redo removal', 7, null)
    process.stdout.write('NOTE_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}

it('S26 T13 discovers, edits and restores a private note after restarting the server with an installed client [cap:SH-65] [cap:CMD-SPREADSHEET-SET-NOTE]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(23)
  })
}, 120_000)

it('S26 T16 compares note discovery, persistence and denied changes over HTTP and MCP [cap:SH-65] [cap:CMD-SPREADSHEET-SET-NOTE]', async () => {
  const http = await compare(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await compare(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(http).toEqual(mcp)
}, 120_000)
