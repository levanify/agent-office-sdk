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

const add = {
  edit: 'addSlide',
  layout: 'Title Only',
  where: 'end',
  title: 'Results',
  notes: 'First note',
} satisfies DeckEdit
const duplicate = { edit: 'duplicateSlide', slide: 'Slide 1' } satisfies DeckEdit
const move = { edit: 'moveSlides', slides: ['Slide 2'], where: 'start' } satisfies DeckEdit
const remove = { edit: 'deleteSlides', slides: ['Slide 2'] } satisfies DeckEdit
const commands = [add, duplicate, move, remove]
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

    const proposal = good(
      sdk.prepare('edit', {
        ...(await basis(writer, sdk)),
        edits: [add, { ...add, title: 'Review', notes: 'Last note' }, duplicate],
      }),
    )
    const first = good(await proposal.send()),
      retry = good(await proposal.send())
    record('add two and duplicate once', [1, 1, true], [first.revision, retry.revision, retry.change === first.change])
    const slides = async (connection: OfficeActionClient) =>
      good(await connection.act('fetch', outline)).outline?.filter((item) => item.place !== 'Deck') ?? []
    const notes = async (connection: OfficeActionClient, place: string) =>
      good(await connection.act('fetch', { id, what: 'content', place: place + '/Notes' })).text?.map(
        (line) => line.text,
      ) ?? []
    const before = await slides(sdk)
    const ids = before.map((item) => item.id)
    record(
      'original and copy have different stable identities',
      [3, true],
      [new Set(ids).size, ids.every((item) => item !== undefined)],
    )
    record(
      'three ordered slides',
      ['Results', 'Results', 'Review'],
      before.map((item) => item.title.split(' (')[0]),
    )
    good(
      await sdk.act('edit', {
        ...(await basis(writer, sdk)),
        edits: [{ edit: 'setNotes', slide: 'Slide 2', text: 'Revised note' }, move],
      }),
    )
    const inspect = async (
      connection: OfficeActionClient,
      operation: string,
      order: readonly number[],
      said: readonly string[],
    ) => {
      const entries = await slides(connection)
      const actual = await Promise.all(entries.map((item) => notes(connection, item.place)))
      record(operation, [order, said.map((note) => [note])], [entries.map((item) => ids.indexOf(item.id)), actual])
    }
    const all = ['Revised note', 'First note', 'Last note']
    await inspect(sdk, 'move the revised copy before the original', [1, 0, 2], all)
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office))
    const live = client(back)

    await inspect(live, 'restart with identity and independent notes', [1, 0, 2], all)
    const outsider = client(await agentOf((await company(office, 'outside')).boss))
    refusal('another organization cannot read titles', 'not_found', await outsider.act('fetch', outline))
    const send = async (...edits: DeckEdit[]) => live.act('edit', { ...(await basis(back, live)), edits })
    refusal('unknown slide', 'invalid', await send({ ...duplicate, slide: 'Slide 99' }))
    refusal('same slide named twice', 'invalid', await send({ ...move, slides: ['Slide 1', 'Slide 1'] }))
    refusal(
      'bad deletion rolls back duplication',
      'invalid',
      await send(duplicate, { ...remove, slides: ['Slide 77'] }),
    )
    await inspect(live, 'invalid requests leave all three unchanged', [1, 0, 2], all)
    const stale = await basis(back, live)
    await team.boss.on(office).edit(id, [{ edit: 'setNotes', slide: 'Slide 3', text: 'Closing note' }])
    refusal(
      'stale deletion',
      'changed_since',
      await live.act('edit', { ...stale, exactRevision: true, edits: [remove] }),
    )
    const gone = good(await send(remove))
    const left = ['Revised note', 'Closing note']
    await inspect(live, 'remove original only', [1, 2], left)
    const undo = good(await live.act('undo', { of: [idIn(gone, 'change')], changeId: back.changeId() }))
    await inspect(live, 'restore exact position and note', [1, 0, 2], ['Revised note', 'First note', 'Closing note'])
    good(await live.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await inspect(live, 'redo deletion', [1, 2], left)
    for (const role of ['viewer', 'commenter']) {
      const member = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const other = client(member)
      record(role + ' cannot see notes', [], await notes(other, 'Slide 1'))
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
    await inspect(live, 'denied requests preserve both slides', [1, 2], left)
    process.stdout.write('SLIDE_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('D06 duplicates, reorders and removes a slide with the installed client [cap:SL-01] [cap:CMD-DECK-ADD-SLIDE] [cap:CMD-DECK-DUPLICATE-SLIDE] [cap:CMD-DECK-MOVE-SLIDES] [cap:CMD-DECK-DELETE-SLIDES]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(37)
  })
}, 120_000)
it('D06 compares slide permissions, order, restart, rollback and undo over HTTP and MCP [cap:SL-01] [cap:CMD-DECK-ADD-SLIDE] [cap:CMD-DECK-DUPLICATE-SLIDE] [cap:CMD-DECK-MOVE-SLIDES] [cap:CMD-DECK-DELETE-SLIDES]', async () => {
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
