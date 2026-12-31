import { taking, actionClient, isRefusal, type OfficeActionClient } from '@office/core'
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

const change = {
  edit: 'setTheme',
  scope: { slide: 'Slide 1' },
  colors: { accent1: '#135724' },
  fonts: { heading: 'Georgia' },
} satisfies DeckEdit
const all = {
  edit: 'setTheme',
  scope: 'all',
  colors: { accent1: '#987654' },
  fonts: { heading: 'Arial' },
} satisfies DeckEdit
const commands = [change]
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
      { edit: 'addSlide', layout: 'Title Slide', title: 'Start', where: 'end' },
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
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

    const show = async (
      connection: OfficeActionClient,
      operation: string,
      expected: string,
      font: string | null,
      slide = 'Slide 1',
    ) => {
      const item = good(await connection.act('fetch', { id, what: 'object', place: 'Theme of ' + slide })).objects?.[0]
      if (!item || item.kind !== 'theme' || item.text === undefined) throw Error('Missing theme')
      const summary = Schema.decodeUnknownSync(
        taking({
          colors: Schema.Record(Schema.String, Schema.String),
          fonts: Schema.optional(Schema.Record(Schema.String, Schema.String)),
          slides: Schema.Array(Schema.String),
        }),
      )(JSON.parse(item.text))
      record(
        operation,
        [expected, font, ['Slide 1', 'Slide 2'], false],
        [
          summary.colors['accent1'],
          summary.fonts?.['heading'] ?? null,
          summary.slides,
          /ppt\/|Notes|Calm Finance|theme1/.test(item.text),
        ],
      )
    }
    await show(sdk, 'preview affected slides before editing', '#1F4E79', 'Arial')
    const proposal = good(sdk.prepare('edit', { ...(await basis(writer, sdk)), edits: [change] }))
    const first = good(await proposal.send()),
      retry = good(await proposal.send())
    record('theme once', [2, 2, true], [first.revision, retry.revision, retry.change === first.change])
    await show(sdk, 'shared palette and title font after change', '#135724', 'Georgia', 'Slide 2')
    const identity = good(await sdk.act('fetch', outline)).outline?.[0]?.id
    if (identity === undefined) throw new Error('Missing slide identity')
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office))
    const live = client(back)

    await show(live, 'restart by identity', '#135724', 'Georgia', identity)
    const outsider = client(await agentOf((await company(office, 'outside')).boss))
    refusal(
      'another organization cannot inspect',
      'not_found',
      await outsider.act('fetch', { id, what: 'object', place: 'Theme of Slide 1' }),
    )
    const send = async (...edits: DeckEdit[]) => live.act('edit', { ...(await basis(back, live)), edits })
    refusal('missing slide', 'invalid', await send({ ...change, scope: { slide: 'Slide 9' } }))
    refusal('empty maps', 'invalid', await send({ edit: 'setTheme', scope: 'all', colors: {}, fonts: {} }))
    refusal('invalid color', 'invalid', await send({ ...all, colors: { light2: '#123' } }))
    refusal('missing Latin name', 'invalid', await send({ ...change, fonts: { heading: '  ' } }))
    refusal('batch rollback', 'invalid', await send(all, { ...change, scope: { slide: 'Slide 9' } }))
    await show(live, 'invalid edits leave theme untouched', '#135724', 'Georgia')
    const stale = await basis(back, live)
    await team.boss.on(office).edit(id, [{ edit: 'setNotes', slide: 'Slide 2', text: 'Keep' }])
    refusal('stale write', 'changed_since', await live.act('edit', { ...stale, exactRevision: true, edits: [all] }))
    const undo = good(await live.act('undo', { of: [idIn(first, 'change')], changeId: back.changeId() }))
    await show(live, 'undo only the design', '#1F4E79', 'Arial')
    const redo = good(await live.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await show(live, 'redo both tokens', '#135724', 'Georgia')
    record(
      'peer note remains',
      'Keep',
      good(await live.act('fetch', { id, what: 'content', place: 'Slide 2/Notes' })).text?.[0]?.text,
    )
    for (const role of ['viewer', 'commenter']) {
      const member = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const other = client(member)
      await show(other, role + ' sees only palette and affected slides', '#135724', null)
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

    await team.boss.on(office).edit(id, [all])
    const review = good(await live.act('undo', { of: [idIn(redo, 'change')], changeId: back.changeId() }))
    record('concurrent theme replacement needs review', 'needs_review', review.status)
    await show(live, 'retain newer design on main', '#987654', 'Arial')
    process.stdout.write('THEME_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('D03 inspects and edits shared colors and fonts using the installed client [cap:SL-05] [cap:CMD-DECK-SET-THEME]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(24)
  })
}, 120_000)
it('D03 compares theme scope, privacy, retry and undo over HTTP and MCP [cap:SL-05] [cap:CMD-DECK-SET-THEME]', async () => {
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
