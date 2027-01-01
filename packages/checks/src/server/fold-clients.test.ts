import { actionClient, actions, isRefusal, type OfficeActionClient } from '@office/core'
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
    const id = idIn(await boss.do('create', { type: 'document', title: 'Folds', in: files.acme.shared }))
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
    const first = { paragraph: 'Sales', named: 'Heading 1' }
    await boss.edit(id, [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [
          first,
          { paragraph: 'North', named: 'Heading 3' },
          { paragraph: 'Details', named: 'Heading 4' },
          first,
          { paragraph: 'South', named: 'Heading 3' },
          { paragraph: 'Region' },
        ],
      },
    ])
    const outline = good(await client.act('fetch', { id, what: 'outline' }))
    record('discover private outline', true, outline.notes?.some((note) => note.includes('document.collapse')) ?? false)
    const headings = Schema.decodeUnknownSync(
      Schema.Array(Schema.Struct({ id: Schema.optional(Schema.String), depth: Schema.optional(Schema.Finite) })),
    )(outline.outline)
      .filter((h) => h.depth !== undefined)
      .map((h) => h.id)
    const [parent, north, details, right, south] = Schema.decodeUnknownSync(
      Schema.Tuple([Schema.String, Schema.String, Schema.String, Schema.String, Schema.String]),
    )(headings)
    const labels = new Map([
      [parent, 'left'],
      [north, 'north'],
      [details, 'details'],
      [right, 'right'],
      [south, 'south'],
    ])
    const action = 'document.collapse'
    const ask = (command: unknown, who = client, changeId = agent.changeId()) =>
      who.act('session', Schema.decodeUnknownSync(actions.session.input)({ id, changeId, command }))
    const refuse = async (
      operation: string,
      expected: string,
      command: unknown,
      who = client,
      changeId = agent.changeId(),
    ) => {
      const reply = await ask(command, who, changeId)
      record(operation, expected, isRefusal(reply) ? reply.refused : 'accepted')
    }
    const start = { action, step: 'start', revision: 1 }
    const opened = good(await ask(start)),
      session = opened.session
    const inspect = { action, step: 'inspect', session }
    const set = { action, step: 'set', revision: 1, session, sequence: 1, headingId: north, expanded: false }
    function check(
      operation: string,
      result: typeof opened,
      sequence: number,
      revision: number,
      visible: readonly string[],
      folded: readonly string[],
    ) {
      const seen = Schema.decodeUnknownSync(
        Schema.Struct({
          revision: Schema.Finite,
          visible: Schema.Array(Schema.String),
          folded: Schema.Array(Schema.String),
        }),
      )(result.screen)
      const names = (ids: readonly string[]) => ids.map((id) => labels.get(id))
      record(
        operation,
        { sequence, revision, visible, folded },
        {
          sequence: result.sequence,
          revision: seen.revision,
          visible: names(seen.visible),
          folded: names(seen.folded),
        },
      )
    }
    check('start view', opened, 1, 1, ['left', 'north', 'details', 'right', 'south'], [])
    const key = agent.changeId()
    const folded = good(await ask(set, client, key))
    check('fold nested heading', folded, 2, 1, ['left', 'north', 'right', 'south'], ['north'])
    const retried = good(await ask(set, client, key))
    record('same request twice', [2, true], [retried.sequence, retried.session === session])
    await refuse('stale sequence', 'changed_since', set)
    const root = { ...set, headingId: parent, sequence: 2 }
    const wrong = good(await client.act('fetch', { id, what: 'object', place: 'paragraph 6' })).objects?.[0]?.id
    await refuse('not a heading', 'invalid', { ...root, headingId: wrong })
    const race = await Promise.all([ask(root), ask(root)])
    record(
      'parallel folds',
      ['3', 'changed_since'],
      race.map((reply) => (isRefusal(reply) ? reply.refused : String(reply.sequence))).sort(),
    )
    check('parent hides descendants', good(await ask(inspect)), 3, 1, ['left', 'right', 'south'], ['left', 'north'])
    const peer = await agentOf(await joins(files.office, files.acme, 'peer', 'editor'))
    await refuse('deny another viewer', 'not_allowed', inspect, connect(peer, origin), peer.changeId())
    const reader = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    await refuse('deny remote control', 'not_allowed', start, connect(reader, origin), reader.changeId())
    const outsider = await agentOf((await company(files.office, 'outside')).boss)
    await refuse('deny other tenant', 'not_found', inspect, connect(outsider, origin), outsider.changeId())
    await boss.edit(id, [{ edit: 'moveBlocks', blocks: [parent, north, details], where: 'end' }])
    const moved = ['right', 'south', 'left']
    check('follow moved heading', good(await ask(inspect)), 3, 2, moved, ['left', 'north'])
    const expand = { ...root, expanded: true, sequence: 3 }
    await refuse('stale revision', 'changed_since', expand)
    check('reveal nested fold', good(await ask({ ...expand, revision: 2 })), 4, 2, [...moved, 'north'], ['north'])
    const update = { action, session, revision: 2 }
    check('undo view change', good(await ask({ ...update, step: 'undo', sequence: 4 })), 5, 2, moved, ['left', 'north'])
    check(
      'redo view change',
      good(await ask({ ...update, step: 'redo', sequence: 5 })),
      6,
      2,
      [...moved, 'north'],
      ['north'],
    )
    const closed = good(await ask({ ...update, step: 'close', sequence: 6 }))
    record(
      'close private view',
      ['closed', 2],
      [closed.status, good(await client.act('fetch', { id, what: 'outline' })).revision],
    )
    await refuse('closed session', 'not_allowed', inspect)
    process.stdout.write('DO14_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W08 T13 controls a private document outline through the installed client [cap:DO-14]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(18)
  })
}, 120_000)
it('W08 folds a duplicate heading and follows its identity on HTTP and MCP [cap:DO-14]', async () => {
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
