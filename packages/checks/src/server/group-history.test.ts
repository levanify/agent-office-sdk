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

const move = { edit: 'setPosition', shapes: ['Slide 1/Group 3'], moveX: 10 } satisfies DeckEdit
const commands = [move]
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
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      { edit: 'addSlide', layout: 'Title Only', title: 'Review', where: 'end', notes: 'Original' },
      {
        edit: 'addShape',
        slide: 'Slide 1',
        kind: 'rect',
        name: 'One',
        position: { x: 90, y: 60, width: 80, height: 60 },
      },
      {
        edit: 'addShape',
        slide: 'Slide 1',
        kind: 'ellipse',
        name: 'Two',
        position: { x: 210, y: 60, width: 70, height: 60 },
      },
      { edit: 'groupShapes', group: true, shapes: ['Slide 1/One', 'Slide 1/Two'] },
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

    const group = async (connection: OfficeActionClient) =>
      good(await connection.act('fetch', { ...outline, place: 'Slide 1' })).outline?.slice(1) ?? []
    const ids = (await group(sdk)).map((item) => item.id)
    record('group and member identities', [3, true], [new Set(ids).size, ids.every((id) => id !== undefined)])
    const inspect = async (connection: OfficeActionClient, operation: string, offset: number, note: string) => {
      const entries = await group(connection)
      const actual = entries.map((item) => [ids.indexOf(item.id), Number(/x ([-0-9.]+), y /.exec(item.title)?.[1])])
      const notes = good(await connection.act('fetch', { id, what: 'content', place: 'Slide 2/Notes' })).text?.map(
        (item) => item.text,
      )
      record(
        operation,
        [
          [
            [0, 90 + offset],
            [1, 90 + offset],
            [2, 210 + offset],
          ],
          [note],
        ],
        [actual, notes],
      )
    }
    await inspect(sdk, 'inspect baseline', 0, 'Original')
    const proposal = good(sdk.prepare('edit', { ...(await basis(writer, sdk)), edits: [move] }))
    const first = good(await proposal.send()),
      retry = good(await proposal.send())
    record('move once', [2, 2, true], [first.revision, retry.revision, retry.change === first.change])
    await inspect(sdk, 'move group and both children', 10, 'Original')
    const change = idIn(first, 'change')
    for (const role of ['viewer', 'commenter']) {
      const person = await agentOf(await joins(office, team, role, role))
      const other = client(person)
      refusal(
        role + ' cannot undo the move',
        'not_allowed',
        await other.act('undo', { of: [change], changeId: person.changeId() }),
      )
    }
    const separate = await agentOf((await company(office, 'outside')).boss)
    refusal(
      'another organization cannot undo the move',
      'not_found',
      await client(separate).act('undo', { of: [change], changeId: separate.changeId() }),
    )
    await team.boss.edit(id, [{ edit: 'setNotes', slide: 'Slide 2', text: 'Keep' }])
    const reversal = good(sdk.prepare('undo', { of: [change], changeId: writer.changeId() }))
    const undo = good(await reversal.send()),
      same = good(await reversal.send())
    record(
      'undo once despite a peer note',
      ['done', 'done', true],
      [undo.status, same.status, idIn(undo, 'change') === idIn(same, 'change')],
    )
    await inspect(sdk, 'undo only the group', 0, 'Keep')
    refusal(
      'duplicate reversal under another request',
      'invalid',
      await sdk.act('undo', { of: [change], changeId: writer.changeId() }),
    )
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office))
    const live = client(back)

    await inspect(live, 'restart between undo and redo', 0, 'Keep')
    const redo = good(live.prepare('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    const again = good(await redo.send()),
      repeat = good(await redo.send())
    record(
      'redo once',
      ['done', 'done', true],
      [again.status, repeat.status, idIn(again, 'change') === idIn(repeat, 'change')],
    )
    await inspect(live, 'redo preserves peer notes and group membership', 10, 'Keep')
    await team.boss.on(office).edit(id, [{ ...move, moveX: 25 }])
    await inspect(live, 'peer moves the same group', 35, 'Keep')
    const review = good(await live.act('undo', { of: [idIn(again, 'change')], changeId: back.changeId() }))
    record('conflicting undo goes to review', 'needs_review', review.status)
    await inspect(live, 'main retains peer geometry', 35, 'Keep')
    process.stdout.write('HISTORY_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('E08 checks grouped movement, undo and redo via the installed client [cap:SL-04]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(17)
  })
}, 120_000)
it('E08 compares group conflicts, permissions and history after restart over HTTP and MCP [cap:SL-04]', async () => {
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
