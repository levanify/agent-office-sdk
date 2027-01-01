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

const at = 'Slide 1/Title 1'
const firstWord = {
  edit: 'setTextStyle',
  at,
  part: { find: 'Q1' },
  style: { bold: true, size: 28, font: 'heading' },
} satisfies DeckEdit
const secondWord = {
  edit: 'setTextStyle',
  at,
  part: { find: ' East' },
  style: { italic: true, highlight: '#FEEDBA' },
} satisfies DeckEdit
const replace = { edit: 'setText', at, part: { find: 'Q1 East' }, text: 'FY25 Europe' } satisfies DeckEdit
const commands = [firstWord, secondWord, replace]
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
      { edit: 'addSlide', layout: 'Title Only', title: 'Q1 East', where: 'end', notes: 'Hidden coaching' },
      { edit: 'setParagraphStyle', at, style: { align: 'centre', spaceAfter: 6 } },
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
    for (const change of [firstWord, replace]) {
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
      from: Schema.Finite,
      to: Schema.Finite,
      paragraph: Schema.Finite,
      style: Schema.Struct({
        bold: Schema.optional(Schema.Boolean),
        size: Schema.optional(Schema.Finite),
        font: Schema.optional(Schema.String),
        italic: Schema.optional(Schema.Boolean),
        highlight: Schema.optional(Schema.String),
      }),
      paragraphStyle: Schema.Struct({ align: Schema.String, spaceAfter: Schema.Finite }),
    })
    const inspect = async (connection: OfficeActionClient, operation: string, expected: readonly unknown[]) => {
      const answer = good(await connection.act('fetch', formats))
      expect(JSON.stringify(answer.objects)).not.toContain('Hidden coaching')
      record(
        operation,
        expected,
        (answer.objects ?? []).map((item) => {
          if (item.kind !== 'textRun' || item.text === undefined) throw Error('Missing text run')
          const state = Schema.decodeUnknownSync(info)(JSON.parse(item.text))
          return [
            state.paragraph,
            state.from,
            state.to,
            state.text,
            state.style,
            state.paragraphStyle.align,
            state.paragraphStyle.spaceAfter,
          ]
        }),
      )
    }
    const old = [[1, 0, 7, 'Q1 East', {}, 'centre', 6]]
    const styled = [
      [1, 0, 4, 'FY25', firstWord.style, 'centre', 6],
      [1, 4, 11, ' Europe', secondWord.style, 'centre', 6],
    ]
    await inspect(sdk, 'read initial defaults', old)
    const proposal = good(sdk.prepare('edit', { ...(await basis(writer, sdk)), edits: commands }))
    const first = good(await proposal.send()),
      retry = good(await proposal.send())
    record(
      'style the words and replace the selection once',
      [2, 2, true],
      [first.revision, retry.revision, retry.change === first.change],
    )
    await inspect(sdk, 'expanded styled title', styled)
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office)),
      live = client(back)

    await inspect(live, 'after restart', styled)
    const outside = client(await agentOf((await company(office, 'outside')).boss))
    refusal('outside organization', 'not_found', await outside.act('fetch', formats))
    const send = async (...edits: DeckEdit[]) => live.act('edit', { ...(await basis(back, live)), edits })
    refusal('unknown style target', 'invalid', await send({ ...firstWord, at: 'Slide 1/Gone' }))
    refusal('missing words', 'invalid', await send(replace))
    refusal('invalid size', 'invalid', await send({ ...firstWord, style: { size: 0 } }))
    refusal('selection past end', 'invalid', await send({ ...replace, part: { from: 3, to: 23 } }))
    refusal(
      'no such shape',
      'invalid',
      await live.act('fetch', { ...formats, place: 'Text format of Slide 2/Title 1' }),
    )
    refusal('atomic rollback', 'invalid', await send({ ...replace, part: { find: 'FY25' }, text: 'Q1' }, secondWord))
    await inspect(live, 'no partial changes', styled)
    const stale = await basis(back, live)
    await team.boss.on(office).edit(id, [{ edit: 'setNotes', slide: 'Slide 1', text: 'Peer notes' }])
    refusal(
      'stale request',
      'changed_since',
      await live.act('edit', { ...stale, exactRevision: true, edits: [replace] }),
    )
    const undo = good(await live.act('undo', { of: [idIn(first, 'change')], changeId: back.changeId() }))
    await inspect(live, 'undo replacement and both styles', old)
    good(await live.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await inspect(live, 'redo on the same words', styled)
    const notes = good(await live.act('fetch', { id, what: 'content', place: 'Slide 1/notes' }))
    record('peer notes survive', 'Peer notes', notes.text?.[0]?.text)
    for (const role of ['viewer', 'commenter']) {
      const member = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const other = client(member)
      await inspect(other, role + ' may inspect runs', styled)
      for (const change of [firstWord, replace]) {
        const command = good(await other.act('fetch', detail(change.edit))).operations?.[0]
        record(role + ' discovery ' + change.edit, 'denied', command?.permission)
        refusal(
          role + ' refusal ' + change.edit,
          'not_allowed',
          await other.act('edit', { ...(await basis(member, other)), edits: [change] }),
        )
      }
    }

    const change = good(await send({ ...replace, part: { find: 'FY25' }, text: 'Plan' }))
    await team.boss.on(office).edit(id, [{ edit: 'setTextStyle', at, part: { find: 'Plan' }, style: { size: 31 } }])
    const review = good(await live.act('undo', { of: [idIn(change, 'change')], changeId: back.changeId() }))
    record('competing text style needs review', 'needs_review', review.status)
    await inspect(live, 'leave peer style intact', [
      [1, 0, 4, 'Plan', { ...firstWord.style, size: 31 }, 'centre', 6],
      styled[1],
    ])
    process.stdout.write('TYPE_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('D07 replaces two styled words and inspects their formatting with the installed client [cap:SL-10] [cap:CMD-DECK-SET-TEXT] [cap:CMD-DECK-SET-TEXT-STYLE]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(30)
  })
}, 120_000)
it('D07 compares mixed title styles, rollback and conflict review over HTTP and MCP [cap:SL-10] [cap:CMD-DECK-SET-TEXT] [cap:CMD-DECK-SET-TEXT-STYLE]', async () => {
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
