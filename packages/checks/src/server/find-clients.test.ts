import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { joinedTypes } from '@office/server'
import type { DeckEdit } from '@office/deck'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
type Observation = {
  readonly operation: string
  readonly expected: unknown
  readonly actual: unknown
  readonly surface: string
}

const basic = {
  edit: 'replaceText',
  find: 'gate',
  replacement: 'door',
  matchCase: false,
  wholeWords: true,
  in: ['Slide 1'],
} satisfies DeckEdit
const command = { ...basic, includeNotes: true } satisfies DeckEdit
const commands = [command]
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
    const id = idIn(await team.boss.do('create', { type: 'deck', title: 'Review', in: team.shared }))

    await team.boss.edit(id, [
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Gate Gate gateway', notes: 'Backstage gate' },
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Second gate', notes: 'Private gate' },
    ])
    const observations: Observation[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual).toEqual(expected)
      observations.push({ surface, operation, expected, actual })
    }
    const refusal = (operation: string, expected: string, result: unknown) => {
      if (!isRefusal(result)) throw Error(operation + ' was accepted')
      record(operation, expected, result.refused)
    }
    const detail = (edit: string) => ({ id, what: 'capabilities', place: 'deck.' + edit }) as const
    for (const change of commands) {
      const command = good(await sdk.act('fetch', detail(change.edit))).operations?.[0]
      const fields = Schema.decodeUnknownSync(
        Schema.Struct({ properties: Schema.Record(Schema.String, Schema.Unknown) }),
      )(command?.schema)
      const keys = Object.keys(change)
        .filter((key) => key !== 'edit')
        .toSorted()
      record(
        'discover ' + change.edit,
        ['deck.' + change.edit, 'editor', 'allowed', keys],
        [command?.id, command?.role, command?.permission, keys.filter((k) => k in fields.properties)],
      )
    }
    const outline = { id, what: 'outline' } as const
    const basis = async (who: Caller, connection: OfficeActionClient) => {
      const read = good(await connection.act('fetch', outline))
      return { id, baseRevision: read.revision, request: read.request, seen: [read.seen], changeId: who.changeId() }
    }

    const content = { id, what: 'content' } as const
    const inspect = async (connection: OfficeActionClient, operation: string, expected: readonly string[]) => {
      const answer = good(await connection.act('fetch', content))
      record(
        operation,
        expected,
        answer.text?.map((t) => t.text),
      )
    }
    const backstage = async (connection: OfficeActionClient, role: string, visible: boolean) => {
      const results = good(await connection.act('search', { query: 'Backstage', type: 'deck' })).results
      record(
        role + ' notes in search',
        visible,
        results.some((r) => r.id === id && r.text?.includes('Backstage') === true),
      )
    }
    const before = ['Gate Gate gateway', 'Backstage gate', 'Second gate', 'Private gate']
    const after = ['door door gateway', 'Backstage door', 'Second gate', 'Private gate']
    await inspect(sdk, 'before replacement', before)
    await backstage(sdk, 'editor', true)
    const proposal = good(sdk.prepare('edit', { ...(await basis(writer, sdk)), edits: commands }))
    const first = good(await proposal.send()),
      retry = good(await proposal.send())
    record('retry scoped replacement', [2, 2, true], [first.revision, retry.revision, retry.change === first.change])
    await inspect(sdk, 'inspect notes and title', after)
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office)),
      live = client(back)

    await inspect(live, 'after restart', after)
    const outside = client(await agentOf((await company(office, 'outside')).boss))
    refusal('outside organization', 'not_found', await outside.act('fetch', content))
    const send = async (...edits: DeckEdit[]) => live.act('edit', { ...(await basis(back, live)), edits })

    refusal('unknown slide', 'invalid', await send({ ...command, in: ['Slide 4'] }))
    refusal('shape is not slide scope', 'invalid', await send({ ...command, in: ['Slide 1/Title 1'] }))
    refusal('notes are not slide scope', 'invalid', await send({ ...command, in: ['Slide 1/notes'] }))
    refusal('no matches', 'invalid', await send(command))
    refusal('empty search', 'invalid', await send({ ...command, find: '' }))
    refusal('empty slide list', 'invalid', await send({ ...command, in: [] }))
    refusal('repeated slide', 'invalid', await send({ ...command, in: ['Slide 2', 'slide 2'] }))
    refusal('silent notes exclusion', 'invalid', await send({ ...basic, find: 'Backstage' }))
    const again = { ...command, find: 'door', replacement: 'entry' }
    refusal('rollback after a valid replacement', 'invalid', await send(again, { ...command, find: 'absent' }))
    await inspect(live, 'atomic original after refusal', after)
    const stale = await basis(back, live)
    await team.boss.on(office).edit(id, [{ edit: 'setNotes', slide: 'Slide 2', text: 'Peer note' }])
    refusal('stale request', 'changed_since', await live.act('edit', { ...stale, exactRevision: true, edits: [again] }))
    const undo = good(await live.act('undo', { of: [idIn(first, 'change')], changeId: back.changeId() }))
    await inspect(live, 'undo across independent note', [...before.slice(0, 3), 'Peer note'])
    good(await live.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await inspect(live, 'redo scoped changes', [...after.slice(0, 3), 'Peer note'])
    for (const role of ['viewer', 'commenter']) {
      const member = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const other = client(member)
      await inspect(other, role + ' sees only slide text', ['door door gateway', 'Second gate'])
      await backstage(other, role, false)
      for (const change of commands) {
        const command = good(await other.act('fetch', detail(change.edit))).operations?.[0]
        record(role + ' discovery ' + change.edit, 'denied', command?.permission)
        refusal(
          role + ' refusal ' + change.edit,
          'not_allowed',
          await other.act('edit', { ...(await basis(member, other)), edits: [change] }),
        )
      }
    }

    const change = good(await send({ ...again, find: 'Backstage', replacement: 'Speaker' }))
    await inspect(live, 'notes-only change', ['door door gateway', 'Speaker door', 'Second gate', 'Peer note'])
    await team.boss.on(office).edit(id, [{ edit: 'setNotes', slide: 'Slide 1', text: 'Peer correction' }])
    const review = good(await live.act('undo', { of: [idIn(change, 'change')], changeId: back.changeId() }))
    record('review conflict in same note', 'needs_review', review.status)
    await inspect(live, 'leave peer text intact', ['door door gateway', 'Peer correction', 'Second gate', 'Peer note'])
    process.stdout.write('FIND_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('D07 scopes title and notes replacement with the installed client [cap:SL-14] [cap:CMD-DECK-REPLACE-TEXT]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(31)
  })
}, 120_000)
it('D07 compares note visibility, search and scoped edits over HTTP and MCP [cap:SL-14] [cap:CMD-DECK-REPLACE-TEXT]', async () => {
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
