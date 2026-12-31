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

const change = { edit: 'setSlide', slide: 'Slide 1', hidden: true } satisfies DeckEdit
const show = { ...change, hidden: false } satisfies DeckEdit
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

    const firstSlide = good(await sdk.act('fetch', outline)).outline?.[0]?.id
    if (firstSlide === undefined) throw Error('Missing slide')
    const inspect = async (connection: OfficeActionClient, operation: string, index: number, hidden: boolean) => {
      const current = good(await connection.act('fetch', { ...outline, place: firstSlide })).outline?.[0]
      const contents = good(await connection.act('fetch', { id, what: 'content', place: firstSlide })).text?.map(
        (item) => item.text,
      )
      record(
        operation,
        [true, 'Slide ' + index, hidden, true],
        [current?.id === firstSlide, current?.place, current?.title.includes('hidden'), contents?.includes('Start')],
      )
    }
    await inspect(sdk, 'default visible slide', 1, false)
    const proposal = good(sdk.prepare('edit', { ...(await basis(writer, sdk)), edits: [change] }))
    const first = good(await proposal.send()),
      retry = good(await proposal.send())
    record('hide once', [2, 2, true], [first.revision, retry.revision, retry.change === first.change])
    await inspect(sdk, 'direct navigation still works', 1, true)
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office)),
      live = client(back)
    await inspect(live, 'retained after restart', 1, true)
    const outsider = client(await agentOf((await company(office, 'outside')).boss))
    refusal('outside organization', 'not_found', await outsider.act('fetch', { ...outline, place: firstSlide }))
    const send = async (...edits: DeckEdit[]) => live.act('edit', { ...(await basis(back, live)), edits })
    refusal('missing slide', 'invalid', await send({ ...show, slide: 'Slide 3' }))
    refusal('rollback after missing layout', 'invalid', await send(show, { ...change, layout: 'Missing layout' }))
    refusal('invalid transition duration', 'invalid', await send({ ...show, advanceMs: 99 }))
    await inspect(live, 'invalid edit leaves original state', 1, true)
    const stale = await basis(back, live)
    await team.boss.on(office).edit(id, [{ edit: 'moveSlides', slides: [firstSlide], where: 'end' }])
    refusal('stale request', 'changed_since', await live.act('edit', { ...stale, exactRevision: true, edits: [show] }))
    await inspect(live, 'reorder preserves status', 2, true)
    const undo = good(await live.act('undo', { of: [idIn(first, 'change')], changeId: back.changeId() }))
    await inspect(live, 'undo exclusion without undoing peer move', 2, false)
    const redo = good(await live.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await inspect(live, 'redo exclusion by identity', 2, true)
    for (const role of ['viewer', 'commenter']) {
      const member = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const other = client(member)
      await inspect(other, role + ' may inspect a skipped slide', 2, true)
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

    await team.boss.on(office).edit(id, [{ ...show, slide: firstSlide }])
    const review = good(await live.act('undo', { of: [idIn(redo, 'change')], changeId: back.changeId() }))
    record('another author changed visibility', 'needs_review', review.status)
    await inspect(live, 'keep current visibility', 2, false)
    process.stdout.write('SKIP_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('D06 hides and restores a slide by identity using the installed client [cap:SL-07] [cap:CMD-DECK-SET-SLIDE]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(22)
  })
}, 120_000)
it('D06 compares skipped-slide navigation, conflict review and restoration over HTTP and MCP [cap:SL-07] [cap:CMD-DECK-SET-SLIDE]', async () => {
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
