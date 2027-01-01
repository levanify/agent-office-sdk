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

const text = 'Forecast'
const target = 'Slide 1/Direction'
const create = {
  edit: 'addShape',
  slide: 'Slide 1',
  kind: 'rect',
  name: 'Direction',
  text,
  position: { x: 100, y: 80, width: 220, height: 10, rotation: 21, flipV: false, flipH: false },
  textStyle: { size: 24 },
  look: { textBox: { fit: 'shrink', minFont: 18 } },
} satisfies DeckEdit
const style = {
  edit: 'setShapeStyle',
  shapes: [target],
  look: { textBox: { fit: 'shrink', minFont: 12 } },
} satisfies DeckEdit
const commands = [create, style]
const format = Schema.Struct({
  text: Schema.String,
  fit: Schema.String,
  minFont: Schema.Finite,
  rendered: Schema.Finite,
  overflow: Schema.Array(Schema.String),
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

    await team.boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end', notes: 'Private' }])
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
    const query = { id, what: 'object', place: 'Text fit of ' + target } as const
    const inspect = async (
      connection: OfficeActionClient,
      operation: string,
      expected: readonly (string | number)[],
    ) => {
      const answer = good(await connection.act('fetch', query))
      const data = Schema.decodeUnknownSync(format)(JSON.parse(answer.objects?.[0]?.text ?? 'null'))
      record(operation, expected, [data.text, data.fit, data.minFont, data.rendered, data.overflow.join(',')])
    }
    const before = [text, 'shrink', 18, 18, 'height']
    const after = [text, 'shrink', 12, 12, 'height']
    const add = good(sdk.prepare('edit', { ...(await basis(writer, sdk)), edits: [create] }))
    const created = good(await add.send()),
      again = good(await add.send())
    record('retry shape creation', [2, 2, true], [created.revision, again.revision, created.change === again.change])
    await inspect(sdk, 'before restyling', before)
    const proposal = good(sdk.prepare('edit', { ...(await basis(writer, sdk)), edits: [style] }))
    const first = good(await proposal.send()),
      retry = good(await proposal.send())
    record('retry minimum font size', [3, 3, true], [first.revision, retry.revision, retry.change === first.change])
    await inspect(sdk, 'inspect text that still overflows', after)
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office)),
      live = client(back)

    await inspect(live, 'after restart', after)
    const outside = client(await agentOf((await company(office, 'outside')).boss))
    refusal('outside organization', 'not_found', await outside.act('fetch', content))
    const send = async (...edits: DeckEdit[]) => live.act('edit', { ...(await basis(back, live)), edits })

    const restore = { ...style, look: create.look }
    refusal('unknown shape', 'invalid', await send({ ...restore, shapes: ['Slide 1/Unknown'] }))
    refusal('notes target', 'invalid', await send({ ...restore, shapes: ['Slide 1/Notes'] }))
    refusal('repeated target', 'invalid', await send({ ...restore, shapes: [target, target] }))
    refusal(
      'minimum below one point',
      'invalid',
      await send({ ...style, look: { textBox: { fit: 'shrink', minFont: 0 } } }),
    )
    refusal(
      'minimum above limit',
      'invalid',
      await send({ ...style, look: { textBox: { fit: 'shrink', minFont: 4001 } } }),
    )
    refusal(
      'minimum without shrinking',
      'invalid',
      await send({ ...style, look: { textBox: { fit: 'none', minFont: 16 } } }),
    )
    refusal(
      'missing shape to inspect',
      'invalid',
      await live.act('fetch', { ...query, place: 'Text fit of Slide 1/Unknown' }),
    )
    refusal(
      'private note is not a shape',
      'invalid',
      await live.act('fetch', { ...query, place: 'Text fit of Slide 1/Notes' }),
    )
    refusal('rollback after valid change', 'invalid', await send(restore, { ...style, shapes: ['Slide 1/Absent'] }))
    await inspect(live, 'atomic original after refusal', after)
    const stale = await basis(back, live)
    await team.boss.on(office).edit(id, [{ edit: 'setNotes', slide: 'Slide 1', text: 'Peer note' }])
    refusal(
      'stale exact revision',
      'changed_since',
      await live.act('edit', { ...stale, exactRevision: true, edits: [restore] }),
    )
    const undo = good(await live.act('undo', { of: [idIn(first, 'change')], changeId: back.changeId() }))
    await inspect(live, 'undo minimum size', before)
    good(await live.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await inspect(live, 'redo shrink floor', after)
    const visible = async (connection: OfficeActionClient) =>
      good(await connection.act('fetch', content)).text?.map((t) => t.text)
    record('preserve peer notes', [text, 'Peer note'], await visible(live))
    for (const role of ['viewer', 'commenter']) {
      const member = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const other = client(member)
      await inspect(other, role + ' sees only slide text', after)
      record(role + ' hidden notes', [text], await visible(other))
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

    const change = good(await send(restore))
    await inspect(live, 'restore previous size', before)
    await team.boss.on(office).edit(id, [{ edit: 'setText', at: target, text: 'Peer correction' }])
    const review = good(await live.act('undo', { of: [idIn(change, 'change')], changeId: back.changeId() }))
    record('review a concurrent rewrite', 'needs_review', review.status)
    await inspect(live, 'leave peer text intact', ['Peer correction', 'shrink', 18, 18, 'height'])
    process.stdout.write('FIT_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('D08 inspects rendered sizes and remaining overflow with the installed client [cap:SL-17] [cap:CMD-DECK-SET-SHAPE-STYLE] [cap:CMD-DECK-ADD-SHAPE]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(37)
  })
}, 120_000)
it('D08 compares shrink floors, remaining overflow, peer edits and role visibility over HTTP and MCP [cap:SL-17] [cap:CMD-DECK-SET-SHAPE-STYLE] [cap:CMD-DECK-ADD-SHAPE]', async () => {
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
