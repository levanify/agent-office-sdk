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
  edit: 'setDesignLayout',
  action: 'createMaster',
  layout: 'Title Slide',
  name: 'Research',
  placeholders: [{ add: 'body', position: { x: 75, y: 140, width: 120, height: 80 } }],
} satisfies DeckEdit
const rename = {
  edit: 'setDesignLayout',
  action: 'editMaster',
  layout: 'Research',
  name: 'Analysis',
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

    const listing = { id, what: 'object', place: 'Slide designs' } as const
    const layouts = async (conn: OfficeActionClient) => {
      const items = good(await conn.act('fetch', listing)).objects ?? []
      return items.map((item) => {
        if (item.kind !== 'slideLayout' || item.text === undefined || /ppt\/|<p:|Click to edit|Private/.test(item.text))
          throw Error('Unexpected design metadata')
        return Schema.decodeUnknownSync(
          Schema.Struct({
            id: Schema.Finite,
            name: Schema.String,
            master: Schema.Struct({ id: Schema.Finite, name: Schema.String }),
            placeholders: Schema.Array(
              Schema.Struct({
                id: Schema.Finite,
                type: Schema.String,
                position: Schema.optional(Schema.Struct({ x: Schema.Finite })),
              }),
            ),
            slides: Schema.Array(Schema.Struct({ place: Schema.String })),
          }),
        )(JSON.parse(item.text))
      })
    }
    const before = await layouts(sdk)
    const names = before.map((entry) => entry.name)
    record(
      'original master and title layout',
      [1, true],
      [new Set(before.map((item) => item.master.id)).size, names.includes('Title Slide')],
    )
    const proposal = good(sdk.prepare('edit', { ...(await basis(writer, sdk)), edits: [change] }))
    const first = good(await proposal.send()),
      retry = good(await proposal.send())
    record('create once', [2, 2, true], [first.revision, retry.revision, retry.change === first.change])
    const designs = await layouts(sdk)
    const created = designs.find((item) => item.name === 'Research')
    const added = created?.placeholders.find((slot) => slot.type === 'body')
    if (!added || !created) throw Error('Missing new design')
    record(
      'distinct master with appended placeholder',
      [names.length + 1, 2, 'Research', 75],
      [designs.length, new Set(designs.map((item) => item.master.id)).size, created.master.name, added.position?.x],
    )
    const layout = created.id
    const position = { x: 135, y: 190, width: 360, height: 185 }
    const move = {
      edit: 'setDesignLayout',
      action: 'editLayout',
      layout,
      placeholders: [{ id: added.id, position }],
    } satisfies DeckEdit
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office)),
      live = client(back)
    const inspect = async (operation: string, master: string, x: number, slide: boolean) => {
      const current = (await layouts(live)).find((item) => item.id === layout)
      record(
        operation,
        [master, x, slide ? ['Slide 2'] : []],
        [
          current?.master.name,
          current?.placeholders.find((s) => s.id === added.id)?.position?.x,
          current?.slides.map((s) => s.place),
        ],
      )
    }
    await inspect('same native ids after restart', 'Research', 75, false)
    const outsider = client(await agentOf((await company(office, 'outside')).boss))
    refusal('outside organization', 'not_found', await outsider.act('fetch', listing))
    const send = async (...edits: DeckEdit[]) => live.act('edit', { ...(await basis(back, live)), edits })
    refusal('missing layout', 'invalid', await send({ ...move, layout: 'Missing' }))
    refusal('duplicate name', 'invalid', await send(change))
    refusal(
      'no position',
      'invalid',
      await send({ ...move, placeholders: [{ id: added.id, position: { ...position, width: 0 } }] }),
    )
    refusal(
      'refuse missing slot and roll back master change',
      'invalid',
      await send(rename, { ...move, placeholders: [{ id: 999999, position }] }),
    )
    await inspect('refused batch preserves original master', 'Research', 75, false)
    good(await send(rename, { edit: 'setDesignLayout', action: 'bind', layout, slide: 'Slide 2' }))
    await inspect('bind by layout ID and rename master', 'Analysis', 75, true)
    const firstMove = good(await send(move))
    await inspect('edit box by ID', 'Analysis', 135, true)
    const stale = await basis(back, live)
    await team.boss.on(office).edit(id, [{ edit: 'setNotes', slide: 'Slide 1', text: 'Keep' }])
    refusal('stale request', 'changed_since', await live.act('edit', { ...stale, exactRevision: true, edits: [move] }))
    const undo = good(await live.act('undo', { of: [idIn(firstMove, 'change')], changeId: back.changeId() }))
    await inspect('undo position only', 'Analysis', 75, true)
    const redo = good(await live.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await inspect('redo position', 'Analysis', 135, true)
    record(
      'peer note remains',
      'Keep',
      good(await live.act('fetch', { id, what: 'content', place: 'Slide 1/Notes' })).text?.[0]?.text,
    )
    for (const role of ['viewer', 'commenter']) {
      const member = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const other = client(member)
      refusal(role + ' cannot inspect designs', 'not_allowed', await other.act('fetch', listing))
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

    await team.boss
      .on(office)
      .edit(id, [{ ...move, placeholders: [{ id: added.id, position: { ...position, x: 188 } }] }])
    const review = good(await live.act('undo', { of: [idIn(redo, 'change')], changeId: back.changeId() }))
    record('concurrent layout replacement needs review', 'needs_review', review.status)
    await inspect('retain newer geometry', 'Analysis', 188, true)
    process.stdout.write('DESIGN_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('D03 authors a master, inspects its template and rebinds a slide using the installed client [cap:SL-06] [cap:CMD-DECK-SET-DESIGN-LAYOUT]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(25)
  })
}, 120_000)
it('D03 compares design access, conflict review and durable template geometry over HTTP and MCP [cap:SL-06] [cap:CMD-DECK-SET-DESIGN-LAYOUT]', async () => {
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
