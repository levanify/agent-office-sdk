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

const change = {
  edit: 'setSection',
  slides: ['Slide 2', 'Slide 3'],
  name: 'Analysis',
  collapsed: true,
} satisfies DeckEdit
const move = { edit: 'setSection', slides: change.slides, where: 'start' } satisfies DeckEdit
const commands = [change, move]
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
      { edit: 'addSlide', layout: 'Title Only', title: 'Aside', where: 'end' },
      { edit: 'addSlide', layout: 'Title Only', title: 'Results', where: 'end' },
      { edit: 'addSlide', layout: 'Title Only', title: 'End', where: 'end' },
      { edit: 'setSlide', slide: 'Slide 2', hidden: true },
      { edit: 'setSlide', slide: 'Slide 4', hidden: true },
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
        'discover ' + change.edit + ' ' + keys.join(', '),
        ['deck.' + change.edit, 'editor', 'allowed', keys],
        [command?.id, command?.role, command?.permission, keys.filter((k) => k in fields.properties)],
      )
    }
    const outline = { id, what: 'outline' } as const
    const basis = async (who: Caller, connection: OfficeActionClient) => {
      const read = good(await connection.act('fetch', outline))
      return { id, baseRevision: read.revision, request: read.request, seen: [read.seen], changeId: who.changeId() }
    }

    const ids =
      good(await sdk.act('fetch', outline)).outline?.flatMap((item) => (item.id === undefined ? [] : [item.id])) ?? []
    const firstSlide = ids[0],
      third = ids[2]
    if (firstSlide === undefined || third === undefined) throw Error('Missing slide')
    const sections = { id, what: 'object', place: 'Slide sections' } as const
    const info = Schema.Struct({
      name: Schema.String,
      slides: Schema.Array(Schema.String),
      firstPlayable: Schema.NullOr(Schema.String),
      collapsed: Schema.Boolean,
    })
    const entries = async (connection: OfficeActionClient) =>
      (good(await connection.act('fetch', sections)).objects ?? []).map((item) => {
        if (item.kind !== 'slideSection' || item.text === undefined) throw Error('Missing section details')
        return { ...Schema.decodeUnknownSync(info)(JSON.parse(item.text)), id: item.id }
      })
    const opening = ['Default Section', false, [0], 0],
      analysis = ['Analysis', true, [1, 2], 2],
      end = ['Default Section', false, [3], -1]
    const normal = [opening, analysis, end],
      moved = [analysis, opening, end]
    const inspect = async (connection: OfficeActionClient, operation: string, expected: readonly unknown[]) => {
      const groups = await entries(connection)
      record(
        operation,
        expected,
        groups.map((group) => [
          group.name,
          group.collapsed,
          group.slides.map((slide) => ids.indexOf(slide)),
          group.firstPlayable === null ? -1 : ids.indexOf(group.firstPlayable),
        ]),
      )
    }
    await inspect(sdk, 'new presentation', [])
    const proposal = good(sdk.prepare('edit', { ...(await basis(writer, sdk)), edits: [change] }))
    const first = good(await proposal.send()),
      retry = good(await proposal.send())
    record('change applied once', [2, 2, true], [first.revision, retry.revision, retry.change === first.change])
    await inspect(sdk, 'native membership', normal)
    const before = await entries(sdk)
    const heading = before[1]
    if (!heading || heading.firstPlayable === null) throw Error('Missing visible target')
    const host = await editor.do('session', {
      id,
      command: { action: 'start', allowControl: true, screen: { slide: firstSlide, black: false } },
    })
    const session = idIn(host, 'session')
    const jump = {
      action: 'send',
      session,
      sequence: 1,
      control: { action: 'jump', slide: heading.firstPlayable },
    } as const
    const reply = good(await sdk.act('session', { id, command: jump, changeId: writer.changeId() }))
    record('jump after presenter consent', ['waiting', 2], [reply.status, reply.sequence])
    const current = good(await sdk.act('fetch', { id, what: 'presentation', place: session })).presentation
    record('only the playable member', ['jump', true], [current?.pending?.action, current?.pending?.slide === third])
    await editor.do('session', { id, command: { action: 'close', session } })
    refusal('closed show', 'not_allowed', await sdk.act('session', { id, command: jump, changeId: writer.changeId() }))
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office)),
      live = client(back)
    await inspect(live, 'retained after restart', normal)
    const outsider = client(await agentOf((await company(office, 'outside')).boss))
    refusal('outside organization', 'not_found', await outsider.act('fetch', sections))
    const send = async (...edits: DeckEdit[]) => live.act('edit', { ...(await basis(back, live)), edits })
    refusal('no change', 'invalid', await send({ edit: 'setSection', slides: heading.slides }))
    refusal('repeated slide', 'invalid', await send({ ...move, slides: ['Slide 2', 'Slide 2'] }))
    refusal('out of order', 'invalid', await send({ ...move, slides: ['Slide 3', 'Slide 2'] }))
    refusal('different headings', 'invalid', await send({ ...move, slides: ['Slide 3', 'Slide 4'] }))
    refusal('partial group', 'invalid', await send({ ...move, slides: ['Slide 2'] }))
    refusal('invalid destination', 'invalid', await send({ ...move, where: { before: 'Slide 3' } }))
    refusal('rollback missing member', 'invalid', await send(move, { ...change, slides: ['Slide 5'] }))
    await inspect(live, 'preserve headings on refusal', normal)
    const done = good(await send({ ...move, slides: heading.slides }))
    await inspect(live, 'move all members', moved)
    record('stable section identity', true, (await entries(live))[0]?.id === heading.id)
    const stale = await basis(back, live)
    await team.boss.on(office).edit(id, [{ edit: 'setNotes', slide: firstSlide, text: 'Peer' }])
    refusal('stale request', 'changed_since', await live.act('edit', { ...stale, exactRevision: true, edits: [move] }))
    const undo = good(await live.act('undo', { of: [idIn(done, 'change')], changeId: back.changeId() }))
    await inspect(live, 'undo reorder without unfolding', normal)
    const redo = good(await live.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await inspect(live, 'redo reorder without unfolding', moved)
    record(
      'retain peer notes',
      'Peer',
      good(await live.act('fetch', { id, what: 'content', place: 'Slide 3/Notes' })).text?.[0]?.text,
    )
    for (const role of ['viewer', 'commenter']) {
      const member = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const other = client(member)
      await inspect(other, role + ' may inspect headings', moved)
      for (const change of [move]) {
        const command = good(await other.act('fetch', detail(change.edit))).operations?.[0]
        record(role + ' discovery ' + change.edit, 'denied', command?.permission)
        refusal(
          role + ' refusal ' + change.edit,
          'not_allowed',
          await other.act('edit', { ...(await basis(member, other)), edits: [change] }),
        )
      }
    }

    await team.boss.on(office).edit(id, [{ ...change, slides: heading.slides, name: 'Team', collapsed: false }])
    const review = good(await live.act('undo', { of: [idIn(redo, 'change')], changeId: back.changeId() }))
    record('review concurrent rename', 'needs_review', review.status)
    await inspect(live, 'keep renamed heading', [['Team', false, [1, 2], 2], opening, end])
    process.stdout.write('SECTION_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('D06 folds and moves a slide section using the installed client [cap:SL-08] [cap:CMD-DECK-SET-SECTION]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(32)
  })
}, 120_000)
it('D06 compares section inspection, presenter approval and conflict review over HTTP and MCP [cap:SL-08] [cap:CMD-DECK-SET-SECTION]', async () => {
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
