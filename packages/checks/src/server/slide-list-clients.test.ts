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

const at = 'Slide 1/Content Placeholder 2'
const style = {
  edit: 'setParagraphStyle',
  at,
  part: { paragraphs: [2, 3] },
  style: {
    indent: 48,
    hanging: 22,
    level: 2,
    spaceAfter: 9,
    spaceBefore: 3,
    lineSpacing: { points: 28 },
    bullet: { numbers: 'a)' },
  },
} satisfies DeckEdit
const move = { edit: 'moveParagraphs', at, paragraphs: [2, 3], to: 3 } satisfies DeckEdit
const commands = [style, move]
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
        layout: 'Title and Content',
        title: 'Agenda',
        texts: ['One\nTwo\nThree\nFour'],
        where: 'end',
        notes: 'Hidden coaching',
      },
      {
        edit: 'setParagraphStyle',
        at,
        style: { indent: 36, hanging: 18, spaceAfter: 1, bullet: { numbers: '1.', from: 3 } },
      },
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

    const formats = { id, what: 'object', place: 'Text format of ' + at } as const

    const info = Schema.Struct({
      text: Schema.String,
      paragraph: Schema.Finite,
      display: Schema.Struct({
        marker: Schema.String,
        level: Schema.Finite,
        indent: Schema.Finite,
        hanging: Schema.Finite,
      }),
      paragraphStyle: Schema.Struct({
        spaceAfter: Schema.Finite,
        spaceBefore: Schema.optional(Schema.Finite),
        lineSpacing: Schema.optional(Schema.Struct({ points: Schema.Finite })),
      }),
    })
    const inspect = async (connection: OfficeActionClient, operation: string, expected: readonly unknown[]) => {
      const answer = good(await connection.act('fetch', formats))
      expect(JSON.stringify(answer.objects)).not.toContain('Hidden coaching')
      record(
        operation,
        expected,
        (answer.objects ?? []).map((item, i) => {
          if (item.kind !== 'textRun' || item.text === undefined) throw Error('Missing text run')
          const state = Schema.decodeUnknownSync(info)(JSON.parse(item.text))
          expect(state.paragraph).toBe(i + 1)
          const { marker, level, indent, hanging } = state.display
          const { spaceAfter, spaceBefore, lineSpacing } = state.paragraphStyle
          return [state.text, marker, level, indent, hanging, spaceAfter, spaceBefore ?? 0, lineSpacing?.points ?? 0]
        }),
      )
    }
    const parent = (label: string, number: number) => [label, number + '.', 1, 36, 18, 1, 0, 0]
    const old = [parent('One', 3), parent('Two', 4), parent('Three', 5), parent('Four', 6)]
    const two = ['Two', 'a)', 2, 48, 22, 9, 3, 28],
      three = ['Three', 'b)', 2, 48, 22, 9, 3, 28]
    const styled = [parent('One', 3), parent('Four', 4), two, three]
    await inspect(sdk, 'read initial defaults', old)
    const proposal = good(sdk.prepare('edit', { ...(await basis(writer, sdk)), edits: commands }))
    const first = good(await proposal.send()),
      retry = good(await proposal.send())
    record(
      'style and move the block once',
      [2, 2, true],
      [first.revision, retry.revision, retry.change === first.change],
    )
    await inspect(sdk, 'nested list after movement', styled)
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office)),
      live = client(back)

    await inspect(live, 'after restart', styled)
    const outside = client(await agentOf((await company(office, 'outside')).boss))
    refusal('outside organization', 'not_found', await outside.act('fetch', formats))
    const send = async (...edits: DeckEdit[]) => live.act('edit', { ...(await basis(back, live)), edits })

    refusal('unknown style target', 'invalid', await send({ ...style, at: 'Slide 1/Gone' }))
    refusal('missing paragraph', 'invalid', await send({ ...style, part: { paragraphs: [5] } }))
    refusal('invalid indent', 'invalid', await send({ ...style, style: { indent: -1 } }))
    refusal('destination past end', 'invalid', await send({ ...move, to: 4 }))
    refusal('destination before first', 'invalid', await send({ ...move, to: 0 }))
    refusal('same destination', 'invalid', await send({ ...move, to: 2 }))
    refusal('non-contiguous range', 'invalid', await send({ ...move, paragraphs: [1, 3] }))
    refusal('repeated item', 'invalid', await send({ ...move, paragraphs: [2, 2] }))
    refusal('unknown shape', 'invalid', await send({ ...move, at: 'Slide 1/Gone' }))
    refusal('atomic rollback', 'invalid', await send({ ...style, style: { indent: 12 } }, { ...move, to: 9 }))
    await inspect(live, 'no partial changes', styled)
    const stale = await basis(back, live)
    await team.boss.on(office).edit(id, [{ edit: 'setNotes', slide: 'Slide 1', text: 'Peer notes' }])
    refusal('stale request', 'changed_since', await live.act('edit', { ...stale, exactRevision: true, edits: [move] }))
    const undo = good(await live.act('undo', { of: [idIn(first, 'change')], changeId: back.changeId() }))
    await inspect(live, 'undo movement and paragraph style', old)
    good(await live.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await inspect(live, 'redo the move', styled)
    const notes = good(await live.act('fetch', { id, what: 'content', place: 'Slide 1/notes' }))
    record('peer notes survive', 'Peer notes', notes.text?.[0]?.text)
    for (const role of ['viewer', 'commenter']) {
      const member = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const other = client(member)
      await inspect(other, role + ' may inspect runs', styled)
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

    const change = good(await send({ ...move, paragraphs: [4], to: 3 }))
    await team.boss
      .on(office)
      .edit(id, [{ edit: 'setParagraphStyle', at, part: { find: 'Two' }, style: { spaceAfter: 10 } }])
    const review = good(await live.act('undo', { of: [idIn(change, 'change')], changeId: back.changeId() }))
    record('competing paragraph style needs review', 'needs_review', review.status)
    await inspect(live, 'leave peer style intact', [
      parent('One', 3),
      parent('Four', 4),
      ['Three', 'a)', 2, 48, 22, 9, 3, 28],
      ['Two', 'b)', 2, 48, 22, 10, 3, 28],
    ])
    process.stdout.write('LIST_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('D07 moves and renumbers a styled block with the installed client [cap:SL-11] [cap:SL-12] [cap:CMD-DECK-SET-PARAGRAPH-STYLE] [cap:CMD-DECK-MOVE-PARAGRAPHS]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(34)
  })
}, 120_000)
it('D07 compares paragraph spacing, list movement and conflict review over HTTP and MCP [cap:SL-11] [cap:SL-12] [cap:CMD-DECK-SET-PARAGRAPH-STYLE] [cap:CMD-DECK-MOVE-PARAGRAPHS]', async () => {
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
