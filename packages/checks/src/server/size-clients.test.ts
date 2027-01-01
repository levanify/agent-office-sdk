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

const fit = {
  edit: 'setSlideSize',
  width: 480,
  height: 720,
  orientation: 'portrait',
  resizePolicy: 'fit',
} satisfies DeckEdit
const crop = { ...fit, resizePolicy: 'crop' } satisfies DeckEdit
const commands = [fit]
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
      { edit: 'addShape', slide: 'Slide 1', kind: 'rect', position: { x: 90, y: 60, width: 180, height: 120 } },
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

    const canvas = async (connection: OfficeActionClient, operation: string, expected: readonly number[]) => {
      const entries = good(await connection.act('fetch', outline)).outline
      const title = entries?.find((item) => item.place === 'Deck')?.title ?? ''
      const size = /Slides are ([\d.]+) by ([\d.]+) points/.exec(title)
      const object = good(await connection.act('fetch', { ...outline, place: 'Slide 1' })).outline?.at(1)
      const box = /x ([-\d.]+), y ([-\d.]+), width ([\d.]+), height ([\d.]+)/.exec(object?.title ?? '')
      if (!size || !box) throw new Error('Missing canvas or anchor in outline')
      record(operation, expected, [...size.slice(1), ...box.slice(1)].map(Number))
    }
    const original = [960, 540, 90, 60, 180, 120],
      fitted = [480, 720, 45, 255, 90, 60],
      cropped = [480, 720, -280, 80, 240, 160]
    await canvas(sdk, 'inspect original canvas and box', original)
    const proposal = good(sdk.prepare('edit', { ...(await basis(writer, sdk)), edits: [fit] }))
    const first = good(await proposal.send()),
      retry = good(await proposal.send())
    record('resize once', [2, 2, true], [first.revision, retry.revision, retry.change === first.change])
    await canvas(sdk, 'fit portrait', fitted)
    await office.close()
    office = openOffice(place, { origin, types })
    await office.listen({ port })
    const back = await agentOf(editor.on(office))
    const live = client(back)

    await canvas(live, 'restart with fitted anchor', fitted)
    const outsider = client(await agentOf((await company(office, 'outside')).boss))
    refusal('another organization cannot inspect', 'not_found', await outsider.act('fetch', outline))
    const send = async (...edits: DeckEdit[]) => live.act('edit', { ...(await basis(back, live)), edits })
    refusal('mismatched orientation', 'invalid', await send({ ...fit, orientation: 'landscape' }))
    refusal('zero width', 'invalid', await send({ ...fit, width: 0 }))
    refusal('oversized', 'invalid', await send({ ...fit, height: 4033 }))
    refusal(
      'roll back earlier resize',
      'invalid',
      await send({ ...fit, width: 720, height: 480, orientation: 'landscape' }, { ...fit, orientation: 'landscape' }),
    )
    await canvas(live, 'invalid requests leave canvas intact', fitted)
    const stale = await basis(back, live)
    await team.boss.on(office).edit(id, [{ edit: 'setNotes', slide: 'Slide 1', text: 'Keep' }])
    refusal('stale resize', 'changed_since', await live.act('edit', { ...stale, exactRevision: true, edits: [crop] }))
    const undo = good(await live.act('undo', { of: [idIn(first, 'change')], changeId: back.changeId() }))
    record('undo size without displacing notes or requiring a draft', 'done', undo.status)
    await canvas(live, 'restore original after note change', original)
    good(await live.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await canvas(live, 'redo fit', fitted)
    const restored = good(
      await send({ ...fit, width: 960, height: 540, orientation: 'landscape', resizePolicy: 'crop' }),
    )
    await canvas(live, 'crop back to landscape', original)
    record('landscape follows redo by exactly four revisions', [2, 6], [retry.revision, restored.revision])
    good(await send(crop))
    await canvas(live, 'crop portrait', cropped)
    record(
      'preserve notes',
      ['Keep'],
      good(await live.act('fetch', { id, what: 'content', place: 'Slide 1/Notes' })).text?.map((item) => item.text),
    )
    for (const role of ['viewer', 'commenter']) {
      const member = await agentOf(await joins(office, { ...team, boss: team.boss.on(office) }, role, role))
      const other = client(member)
      const cover = good(await other.act('fetch', outline)).outline?.find((item) => item.place === 'Deck')
      const slide = good(await other.act('fetch', { ...outline, place: 'Slide 1' })).outline
      record(
        role + ' sees page dimensions without the off-slide object',
        [true, ['Slide 1']],
        [cover?.title.includes('480 by 720 points'), slide?.map((item) => item.place)],
      )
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
    await canvas(live, 'denied requests preserve the canvas', cropped)
    process.stdout.write('SIZE_OBSERVATIONS ' + JSON.stringify(observations) + '\n')
    return observations.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('D08 checks resize history revisions, independent notes and off-slide privacy with the installed client [cap:SL-02] [cap:CMD-DECK-SET-SLIDE-SIZE]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(26)
  })
}, 120_000)
it('D08 compares fit, crop, undo revisions and restricted slide visibility over HTTP and MCP [cap:SL-02] [cap:CMD-DECK-SET-SLIDE-SIZE]', async () => {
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
