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

const language = 'en-US'
const key = 'Proofing en-US of Slide 1'
const schema = Schema.Struct({
  language: Schema.Literal(language),
  was: Schema.String,
  from: Schema.Finite,
  to: Schema.Finite,
  replacement: Schema.String,
  original: Schema.String,
})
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
      {
        edit: 'addSlide',
        layout: 'Title Only',
        where: 'end',
        title: 'Teh plan and teh update',
        notes: 'Teh private note',
      },
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'I recieve it' },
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

    const content = { id, what: 'content' } as const
    const query = { id, what: 'object', place: key } as const
    const inspect = async (connection: OfficeActionClient, operation: string, expected: readonly string[]) => {
      const answer = good(await connection.act('fetch', content))
      record(
        operation,
        expected,
        answer.text?.map((t) => t.text),
      )
    }
    const result = good(await sdk.act('fetch', query))
    const suggestions =
      result.objects?.map((item) => ({
        at: item.id,
        fix: Schema.decodeUnknownSync(schema)(JSON.parse(item.text ?? 'null')),
      })) ?? []
    record(
      'find both spelling mistakes',
      [
        ['Teh', 0, 3, 'The'],
        ['teh', 13, 16, 'the'],
      ],
      suggestions.map(({ fix: f }) => [f.original, f.from, f.to, f.replacement]),
    )
    const proposalOne = suggestions[0],
      proposalTwo = suggestions[1]
    if (proposalOne?.at === undefined || proposalTwo?.at === undefined) throw Error('Missing fixes')
    const {
      at,
      fix: { was, from, to, replacement },
    } = proposalOne
    const firstFix = { from, to, replacement }
    const command = { edit: 'applyProofing', at, language, was, fixes: [firstFix] } satisfies DeckEdit
    const commands = [command]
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

    const before = ['Teh plan and teh update', 'Teh private note', 'I recieve it']
    const after = ['The plan and teh update', 'Teh private note', 'I recieve it']
    await inspect(sdk, 'before proofing', before)
    const proposal = good(sdk.prepare('edit', { ...(await basis(writer, sdk)), edits: commands }))
    const first = good(await proposal.send()),
      retry = good(await proposal.send())
    record(
      'retry proofing without duplicate changes',
      [2, 2, true],
      [first.revision, retry.revision, retry.change === first.change],
    )
    await inspect(sdk, 'inspect selected correction', after)
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office)),
      live = client(back)

    await inspect(live, 'after restart', after)
    const outside = client(await agentOf((await company(office, 'outside')).boss))
    refusal('outside organization', 'not_found', await outside.act('fetch', content))
    const send = async (...edits: DeckEdit[]) => live.act('edit', { ...(await basis(back, live)), edits })

    refusal('stale suggestion', 'changed_since', await send(command))
    const latest = good(await live.act('fetch', query)).objects ?? []
    const pending = Schema.decodeUnknownSync(schema)(JSON.parse(latest[0]?.text ?? 'null'))
    record(
      'one current suggestion',
      ['teh', 13, 16, 1, true],
      [pending.original, pending.from, pending.to, latest.length, pending.was !== was],
    )
    const fix = { from: pending.from, to: pending.to, replacement: pending.replacement }
    const next = { ...command, was: pending.was, fixes: [fix] }
    refusal('unknown shape', 'invalid', await send({ ...next, at: 'Slide 2/Unknown' }))
    refusal('notes target', 'invalid', await send({ ...next, at: 'Slide 1/Notes' }))
    refusal('overlap', 'invalid', await send({ ...next, fixes: [fix, fix] }))
    refusal('empty list', 'invalid', await send({ ...next, fixes: [] }))
    refusal('outside shape', 'invalid', await send({ ...next, fixes: [{ ...fix, to: 100 }] }))
    refusal('line break', 'invalid', await send({ ...next, fixes: [{ ...fix, replacement: 'a\nb' }] }))
    refusal('no change', 'invalid', await send({ ...next, fixes: [{ ...fix, replacement: pending.original }] }))
    refusal('rollback after valid fix', 'invalid', await send(next, { ...next, at: 'Slide 2/Absent' }))
    await inspect(live, 'atomic original after refusal', after)
    const stale = await basis(back, live)
    await team.boss.on(office).edit(id, [{ edit: 'setNotes', slide: 'Slide 1', text: 'Peer note' }])
    refusal(
      'stale exact revision',
      'changed_since',
      await live.act('edit', { ...stale, exactRevision: true, edits: [next] }),
    )
    const undo = good(await live.act('undo', { of: [idIn(first, 'change')], changeId: back.changeId() }))
    await inspect(live, 'undo preserves edited notes', ['Teh plan and teh update', 'Peer note', 'I recieve it'])
    good(await live.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await inspect(live, 'redo one correction', ['The plan and teh update', 'Peer note', 'I recieve it'])
    for (const role of ['viewer', 'commenter']) {
      const member = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const other = client(member)
      await inspect(other, role + ' sees only slide text', ['The plan and teh update', 'I recieve it'])
      refusal(role + ' inspect suggestions', 'not_allowed', await other.act('fetch', query))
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

    const change = good(await send(next))
    await inspect(live, 'finish remaining correction', ['The plan and the update', 'Peer note', 'I recieve it'])
    await team.boss.on(office).edit(id, [{ edit: 'setText', at: 'Slide 1/Title 1', text: 'Peer correction' }])
    const review = good(await live.act('undo', { of: [idIn(change, 'change')], changeId: back.changeId() }))
    record('review a concurrent rewrite', 'needs_review', review.status)
    await inspect(live, 'leave peer text intact', ['Peer correction', 'Peer note', 'I recieve it'])
    process.stdout.write('PROOFING_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('D07 applies one current spelling suggestion with the installed client [cap:SL-15] [cap:CMD-DECK-APPLY-PROOFING]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(32)
  })
}, 120_000)
it('D07 compares inspected suggestions, privacy, peer changes and stale corrections over HTTP and MCP [cap:SL-15] [cap:CMD-DECK-APPLY-PROOFING]', async () => {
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
