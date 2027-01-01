import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { joinedTypes } from '@office/server'
import type { DeckEdit } from '@office/deck'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { picture } from '../decks/try-deck.ts'
import { sent } from './changed-in-office.ts'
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

const solid = { edit: 'setBackground', slides: ['Slide 1'], background: '#2468AC' } satisfies DeckEdit
const gradient = { ...solid, background: { from: '#13579B', to: '#ACE024', angle: 135 } } satisfies DeckEdit
const reset = { ...solid, background: null } satisfies DeckEdit
const commands = [solid]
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

    const inspect = async (connection: OfficeActionClient, slide = 'Slide 1') => {
      const item = good(await connection.act('fetch', { id, what: 'object', place: 'Background of ' + slide }))
        .objects?.[0]
      if (!item || item.kind !== 'background' || item.text === undefined) throw new Error('The background was missing')
      const summary = Schema.decodeUnknownSync(
        Schema.Struct({
          source: Schema.String,
          fill: Schema.Struct({
            kind: Schema.String,
            ink: Schema.optional(Schema.Struct({ colour: Schema.String })),
            stops: Schema.optional(Schema.Array(Schema.Struct({ colour: Schema.String }))),
            angle: Schema.optional(Schema.Finite),
          }),
        }),
      )(JSON.parse(item.text))
      return {
        source: summary.source,
        kind: summary.fill.kind,
        details: [
          summary.fill.ink?.colour ?? null,
          summary.fill.angle ?? null,
          summary.fill.stops?.map((stop) => stop.colour) ?? null,
        ],
        private: /u_logo|ppt\/|media|\.png/.test(item.text),
      }
    }
    const show = async (
      connection: OfficeActionClient,
      operation: string,
      source: string,
      kind: string,
      details: readonly unknown[] = [
        source === 'layout' ? '#17324D' : source === 'master' ? '#FFFFFF' : null,
        null,
        null,
      ],
      slide = 'Slide 1',
    ) => {
      const current = await inspect(connection, slide)
      record(
        operation,
        [source, kind, details, false],
        [current.source, current.kind, current.details, current.private],
      )
    }
    await show(sdk, 'inherit layout', 'layout', 'solid')
    await show(sdk, 'inherit master', 'master', 'solid', undefined, 'Slide 2')
    const proposal = good(sdk.prepare('edit', { ...(await basis(writer, sdk)), edits: [solid] }))
    const first = good(await proposal.send()),
      retry = good(await proposal.send())
    record('fill once', [2, 2, true], [first.revision, retry.revision, retry.change === first.change])
    await show(sdk, 'solid colour', 'slide', 'solid', ['#2468AC', null, null])
    good(await sdk.act('edit', { ...(await basis(writer, sdk)), edits: [gradient] }))
    const stops = [null, 135, ['#13579B', '#ACE024']]
    await show(sdk, 'two stops at 135 degrees', 'slide', 'gradient', stops)
    const identity = good(await sdk.act('fetch', outline)).outline?.[0]?.id
    if (identity === undefined) throw new Error('Missing slide identity')
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office))
    const live = client(back)

    await show(live, 'reopen by stable identity', 'slide', 'gradient', stops, identity)
    const outsider = client(await agentOf((await company(office, 'outside')).boss))
    refusal(
      'another organization cannot inspect',
      'not_found',
      await outsider.act('fetch', { id, what: 'object', place: 'Background of Slide 1' }),
    )
    const send = async (...edits: DeckEdit[]) => live.act('edit', { ...(await basis(back, live)), edits })
    refusal(
      'unsupported angle',
      'invalid',
      await send({ ...gradient, background: { ...gradient.background, angle: 361 } }),
    )
    refusal('invalid colour rolls back reset', 'invalid', await send(reset, { ...solid, background: '#135' }))
    refusal('missing slide', 'invalid', await send({ ...solid, slides: ['Slide 9'] }))
    refusal('duplicate slide', 'invalid', await send({ ...solid, slides: ['Slide 1', 'Slide 1'] }))
    await show(live, 'invalid edits leave the gradient', 'slide', 'gradient', stops)
    const stale = await basis(back, live)
    await team.boss.on(office).edit(id, [{ edit: 'setNotes', slide: 'Slide 2', text: 'Keep' }])
    refusal('stale reset', 'changed_since', await live.act('edit', { ...stale, exactRevision: true, edits: [reset] }))
    const upload = await sent(back, 'Picture.png', picture)
    const replaced = good(await send({ ...solid, background: { upload } }))
    await show(live, 'picture with no internal path', 'slide', 'picture')
    const undo = good(await live.act('undo', { of: [idIn(replaced, 'change')], changeId: back.changeId() }))
    await show(live, 'undo picture', 'slide', 'gradient', stops)
    good(await live.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await show(live, 'redo picture', 'slide', 'picture')
    for (const role of ['viewer', 'commenter']) {
      const member = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const other = client(member)
      await show(other, role + ' sees picture without a package path', 'slide', 'picture')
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
    await show(live, 'denied edits keep picture', 'slide', 'picture')
    good(await send(reset))
    await show(live, 'remove local override', 'layout', 'solid')
    await show(live, 'other slide retains master', 'master', 'solid', undefined, 'Slide 2')
    process.stdout.write('FILL_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('D03 switches slide fills and restores the layout using the installed client [cap:SL-03] [cap:CMD-DECK-SET-BACKGROUND]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(26)
  })
}, 120_000)
it('D03 compares slide fill sources, picture privacy and undo over HTTP and MCP [cap:SL-03] [cap:CMD-DECK-SET-BACKGROUND]', async () => {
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
