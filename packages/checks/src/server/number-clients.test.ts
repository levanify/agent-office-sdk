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

const change = { edit: 'setSlideNumbers', slides: ['Slide 2'], format: 'Page {n}', start: 7 } satisfies DeckEdit
const footer = { edit: 'setFooter', number: true, date: 'April', text: 'Review copy' } satisfies DeckEdit
const commands = [footer, change]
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
      { edit: 'setSlide', slide: 'Slide 2', hidden: true },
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

    const ids =
      good(await sdk.act('fetch', outline)).outline?.flatMap((item) => (item.id === undefined ? [] : [item.id])) ?? []
    const second = ids[1]
    if (second === undefined) throw Error('Missing slide')
    const counters = { id, what: 'object', place: 'Slide numbers' } as const
    const info = Schema.Struct({
      start: Schema.Finite,
      value: Schema.Finite,
      field: Schema.Boolean,
      format: Schema.NullOr(Schema.String),
      label: Schema.NullOr(Schema.String),
    })
    const inspect = async (
      connection: OfficeActionClient,
      operation: string,
      order: readonly number[],
      start: number,
      formats: readonly (string | null)[],
    ) => {
      const data = good(await connection.act('fetch', counters)).objects ?? []
      const expected = order.map((position, i) => {
        const fmt = formats[i] ?? null
        return [position, start, start + i, fmt !== null, fmt, fmt?.replace('{n}', String(start + i)) ?? null]
      })
      record(
        operation,
        expected,
        data.map((item) => {
          if (item.kind !== 'slideNumber' || item.text === undefined) throw Error('Missing counter')
          const state = Schema.decodeUnknownSync(info)(JSON.parse(item.text))
          return [ids.indexOf(item.id), state.start, state.value, state.field, state.format, state.label]
        }),
      )
    }
    const normal = [0, 1, 2],
      moved = [1, 0, 2],
      custom = ['Page {n}', '{n}', '{n}']
    await inspect(sdk, 'initial values without fields', normal, 1, [null, null, null])
    const proposal = good(sdk.prepare('edit', { ...(await basis(writer, sdk)), edits: commands }))
    const first = good(await proposal.send()),
      retry = good(await proposal.send())
    record(
      'apply footer and counter once',
      [2, 2, true],
      [first.revision, retry.revision, retry.change === first.change],
    )
    await inspect(sdk, 'number skipped slide too', normal, 7, ['{n}', 'Page {n}', '{n}'])
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office)),
      live = client(back)
    await inspect(live, 'after restart', normal, 7, ['{n}', 'Page {n}', '{n}'])
    const outsider = client(await agentOf((await company(office, 'outside')).boss))
    refusal('outside organization', 'not_found', await outsider.act('fetch', counters))
    const send = async (...edits: DeckEdit[]) => live.act('edit', { ...(await basis(back, live)), edits })
    refusal('no change', 'invalid', await send({ edit: 'setSlideNumbers' }))
    refusal('missing field', 'invalid', await send({ ...change, format: 'Page' }))
    refusal('repeated placeholder', 'invalid', await send({ ...change, format: 'Page {n} of {n}' }))
    refusal('invalid start', 'invalid', await send({ ...change, start: -1 }))
    refusal('repeated slide', 'invalid', await send({ ...change, slides: [second, second] }))
    refusal('missing slide', 'invalid', await send({ ...change, slides: ['Slide 4'] }))
    refusal(
      'rollback after invalid footer',
      'invalid',
      await send({ ...change, start: 8 }, { ...footer, slides: ['Slide 5'] }),
    )
    await inspect(live, 'no partial changes', normal, 7, ['{n}', 'Page {n}', '{n}'])
    const stale = await basis(back, live)
    await team.boss.on(office).edit(id, [{ edit: 'moveSlides', slides: [second], where: 'start' }])
    refusal(
      'stale request',
      'changed_since',
      await live.act('edit', { ...stale, exactRevision: true, edits: [change] }),
    )
    await inspect(live, 'peer move changes counter', moved, 7, custom)
    const undo = good(await live.act('undo', { of: [idIn(first, 'change')], changeId: back.changeId() }))
    await inspect(live, 'undo fields but keep peer move', moved, 1, [null, null, null])
    good(await live.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await inspect(live, 'redo on correct slide', moved, 7, custom)
    for (const role of ['viewer', 'commenter']) {
      const member = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const other = client(member)
      await inspect(other, role + ' may read labels', moved, 7, custom)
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

    const clear = good(await send({ edit: 'setSlideNumbers', slides: [second], format: null }))
    await inspect(live, 'remove one field', moved, 7, [null, '{n}', '{n}'])
    good(await live.act('undo', { of: [idIn(clear, 'change')], changeId: back.changeId() }))
    await inspect(live, 'restore removed format', moved, 7, custom)
    const startChange = good(await send({ edit: 'setSlideNumbers', start: 2 }))
    await inspect(live, 'new start keeps all formats', moved, 2, custom)
    await team.boss.on(office).edit(id, [{ edit: 'setSlideNumbers', start: 18 }])
    const review = good(await live.act('undo', { of: [idIn(startChange, 'change')], changeId: back.changeId() }))
    record('competing starts require review', 'needs_review', review.status)
    await inspect(live, 'keep peer counter', moved, 18, custom)
    process.stdout.write('NUMBER_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('D06 numbers a deck and inspects reordered labels using the installed client [cap:SL-09] [cap:CMD-DECK-SET-SLIDE-NUMBERS] [cap:CMD-DECK-SET-FOOTER]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(34)
  })
}, 120_000)
it('D06 compares counter rendering, conflict review and restoration over HTTP and MCP [cap:SL-09] [cap:CMD-DECK-SET-SLIDE-NUMBERS] [cap:CMD-DECK-SET-FOOTER]', async () => {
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
