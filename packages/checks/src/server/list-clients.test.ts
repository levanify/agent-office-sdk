import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

const fields = Schema.Struct({
  properties: Schema.Struct({
    level: Schema.Struct({ minimum: Schema.Finite, maximum: Schema.Finite }),
    continues: Schema.Struct({}),
    restartAt: Schema.Struct({ minimum: Schema.Finite, maximum: Schema.Finite }),
  }),
})
type Connect = (agent: Caller, origin: string) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', connect: Connect) {
  const files = await openFiles()
  try {
    const { boss, origin } = files
    const agent = await agentOf(boss)
    const client = connect(agent, origin)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Series', in: files.acme.shared }))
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
    const words = ['Start', 'Nested', 'Aside', 'Return', 'End']
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: words.map((paragraph) => ({ paragraph })) },
      { edit: 'setList', paragraphs: ['paragraph 1', 'paragraph 2'], list: { numbers: '1.1.1' } },
      { edit: 'setParagraphStyle', at: 'paragraph 4', style: { startOnNewPage: true } },
    ])
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.setList' }))
    const [edit] = info.operations ?? []
    const { level, restartAt } = Schema.decodeUnknownSync(fields)(edit?.schema).properties
    record(
      'discover numbering',
      { permission: 'allowed', level: [1, 9], restart: [0, 32767] },
      {
        permission: edit?.permission,
        level: [level.minimum, level.maximum],
        restart: [restartAt.minimum, restartAt.maximum],
      },
    )
    const paragraph = async (n: number) => {
      const reply = good(await client.act('fetch', { id, what: 'object', place: 'paragraph ' + n }))
      const entry = reply.objects?.[0]
      if (entry === undefined) throw Error('Missing list item')
      return entry
    }
    const original: string[] = []
    for (let n = 1; n <= 5; n++) original.push((await paragraph(n)).id)
    const [start, nested, , back, end] = Schema.decodeUnknownSync(
      Schema.Tuple([Schema.String, Schema.String, Schema.String, Schema.String, Schema.String]),
    )(original)
    expect(new Set(original).size).toBe(5)
    async function inspect(operation: string, revision: number, kinds: readonly string[]) {
      const entries = []
      for (let n = 1; n <= 5; n++) entries.push(await paragraph(n))
      record(
        operation,
        { revision, kinds, words, stable: true },
        {
          revision: good(await client.act('fetch', { id, what: 'outline' })).revision,
          kinds: entries.map((x) => x.kind),
          words: entries.map((x) => x.text),
          stable: entries.every((x, i) => x.id === original[i]),
        },
      )
    }
    async function command(paragraphs: readonly string[], how: Readonly<Record<string, unknown>>) {
      const answer = good(await client.act('fetch', { id, what: 'outline' }))
      return {
        id,
        baseRevision: answer.revision,
        request: answer.request,
        seen: [answer.seen],
        changeId: agent.changeId(),
        edits: [{ edit: 'setList', paragraphs: [...paragraphs], ...how }],
      }
    }
    good(await client.act('edit', await command([nested], { level: 2 })))
    const intro = ['list item 1.', 'list item 1.1', 'paragraph']
    await inspect('nest second', 2, [...intro, 'paragraph', 'paragraph'])
    const continued = good(client.prepare('edit', await command([back, end], { continues: start })))
    const first = good(await continued.send()),
      retry = good(await continued.send())
    record(
      'retry continuation',
      { revision: 3, retry: 3, same: true },
      {
        revision: first.revision,
        retry: retry.revision,
        same: first.change !== undefined && retry.change === first.change,
      },
    )
    const after = [...intro, 'list item 2.', 'list item 3.']
    await inspect('resume after break', 3, after)
    const invalid = await client.act('edit', await command([back], { continues: start, list: { numbers: 'A.' } }))
    if (!isRefusal(invalid)) throw Error('Conflicting templates accepted')
    record(
      'reject conflict',
      { refused: 'invalid', revision: 3 },
      { refused: invalid.refused, revision: good(await client.act('fetch', { id, what: 'outline' })).revision },
    )
    const restart = good(await client.act('edit', await command([back], { restartAt: 7 })))
    if (restart.change === undefined) throw Error('No restart change')
    await inspect('restart suffix', 4, [...intro, 'list item 7.', 'list item 8.'])
    good(await client.act('undo', { of: [restart.change], changeId: agent.changeId() }))
    await inspect('undo restart', 5, after)
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    const basis = good(await viewer.act('fetch', { id, what: 'object', place: back }))
    const blocked = await viewer.act('edit', {
      id,
      baseRevision: basis.revision,
      request: basis.request,
      seen: [basis.seen],
      changeId: person.changeId(),
      edits: [{ edit: 'setList', paragraphs: [back], restartAt: 8 }],
    })
    if (!isRefusal(blocked)) throw Error('Viewer restarted numbering')
    record(
      'deny viewer restart',
      { refused: 'not_allowed', revision: 5 },
      { refused: blocked.refused, revision: good(await client.act('fetch', { id, what: 'outline' })).revision },
    )
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place: back })
    if (!isRefusal(denied)) throw Error('Foreign list disclosed')
    expect(denied.message).not.toMatch(/Nested|Aside/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('DO12_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W02 T13 continues numbering and restarts a suffix through the installed client [cap:DO-12]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(9)
  })
}, 120_000)
it('W02 continues numbered paragraphs and undoes the same restart on HTTP and MCP [cap:DO-12]', async () => {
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
