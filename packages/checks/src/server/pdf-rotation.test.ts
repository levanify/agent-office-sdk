import { byDefault, actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { pdfPages, picturePainter } from '@office/server'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { sent } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'

import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { headersOf, agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

import { openPdf } from '@office/pdf'
import { placedPdf } from './placed-pdf.cases.ts'
const turn = { edit: 'imageRotation', object: 'i_A', origin: 'center', angle: 90 }
const old = { id: 'i_A', angle: 0, matrix: [0, 60, -20, 0, 70, 40] }
const rotated = { id: 'i_A', angle: 90, matrix: [-60, 0, 0, -20, 90, 80] }

it('L09 composes the placement and crop with a quarter turn on a hand-written PDF page [cap:PD-16] [cap:CMD-PDF-IMAGE-ROTATION]', () => {
  const doc = openPdf(placedPdf())
  expect(isRefusal(doc)).toBe(false)
  const page = good(good(doc).render({ page: 1 }))
  expect(page).toHaveProperty('images', [old])
  expect(good(doc).images()).toHaveLength(2)
})

type Connect = (who: Caller) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', via: (origin: string) => Connect) {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const origin = 'http://127.0.0.1:' + port
  const painter = await picturePainter(new URL('../../../draw/fonts/', import.meta.url))
  const launch = () => openOffice(place, { types: [pdfPages()], origin, painter })
  let office = launch()
  try {
    await office.listen({ port })
    const team = await company(office, 'reader'),
      connect = via(origin)
    const editor = await agentOf(await joins(office, team, 'writer', 'editor'))
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Pages',
        from: await sent(team.boss, 'Pages.pdf', placedPdf()),
        in: team.shared,
      }),
    )
    const client = connect(editor)
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual, operation).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const viewer = connect(await agentOf(await joins(office, team, 'viewer', 'viewer')))
    const outsider = connect(await agentOf((await company(office, 'other')).boss))
    const detail = { id, what: 'capabilities', place: 'pdf.imageRotation' } as const
    const command = good(await client.act('fetch', detail)).operations?.[0]
    record(
      'discover',
      [turn, 'editor', 1, 'edit', 'allowed'],
      [command?.example, command?.role, command?.version, command?.action, command?.permission],
    )
    record('viewer permission', 'denied', good(await viewer.act('fetch', detail)).operations?.[0]?.permission)
    const ask = { id, what: 'object', place: 'page 1' } as const
    const read = async (who: OfficeActionClient) => good(await who.act('fetch', ask))
    const initial = await read(client)
    const inspect = (reply: typeof initial) =>
      Schema.decodeUnknownSync(Schema.Struct({ images: Schema.Array(Schema.Unknown) }))(reply.objects?.[0]?.pdf).images
    record('placed image', [old], inspect(initial))
    const based = (on: typeof initial) => ({
      id,
      baseRevision: on.revision,
      seen: [on.seen],
      request: on.request,
      changeId: editor.changeId(),
    })
    const denied = (operation: string, expected: string, result: unknown) =>
      record(operation, expected, isRefusal(result) ? result.refused : 'accepted')
    denied('viewer writes', 'not_allowed', await viewer.act('edit', { ...based(await read(viewer)), edits: [turn] }))
    denied('other tenant', 'not_found', await outsider.act('fetch', ask))
    denied('other tenant export', 'not_found', await outsider.act('download', { id, format: 'pdf' }))
    denied('viewer original', 'not_allowed', await viewer.act('download', { id, format: 'original' }))
    const picture = async (who: OfficeActionClient) => good(await who.act('fetch', { ...ask, what: 'picture' })).picture
    const first = await picture(viewer)
    for (const [reason, why, bad] of [
      ['missing placement', 'deleted', { object: 'i_Gone' }],
      ['outside a turn', 'invalid', { angle: 361 }],
      ['unknown pivot', 'invalid', { origin: 'top' }],
      ['unexpected upload', 'invalid', { asset: 'private' }],
    ] as const) {
      denied(
        reason,
        why,
        await client.act('edit', { ...based(await read(client)), edits: [turn, { ...turn, ...bad }] }),
      )
    }
    const peer = connect(await agentOf(team.boss))
    const stale = await read(peer)
    const before = await read(client)
    record('rejected batches atomic', [0, [old]], [before.revision, inspect(before)])
    const prepared = good(client.prepare('edit', { ...based(before), edits: [turn] }))
    const firstReply = good(await prepared.send()),
      change = idIn(firstReply, 'change')
    const retry = good(await prepared.send())
    record('one revision on retry', [1, 1, true], [firstReply.revision, retry.revision, change === retry.change])
    denied(
      'competing turn',
      'changed_since',
      await peer.act('edit', { ...based(stale), edits: [{ ...turn, angle: 45 }] }),
    )
    record('viewer redraw', true, first !== (await picture(viewer)))
    const snapshot = await fetch(origin + '/v1/files/' + id + '/snapshot', {
      headers: headersOf(editor.key),
    })
    record('manifest only', { pages: 2 }, await snapshot.json())
    const download = async (who: OfficeActionClient, format: 'pdf' | 'original', place?: string) => {
      const result = good(await who.act('download', { id, format, ...(place === undefined ? {} : { place }) }))
      const response = await fetch(Schema.decodeUnknownSync(Schema.String)(result.url))
      expect(response.status).toBe(200)
      return Buffer.from(await response.arrayBuffer())
    }
    record('original untouched', true, (await download(client, 'original')).equals(placedPdf()))
    const painted = await download(viewer, 'pdf', 'page 1')
    record('viewer rendering omits placements', false, painted.includes('/AOImages'))
    const saved = await download(client, 'pdf')
    record('native stream', true, saved.includes('q 0 -60 20 0 70 110 cm /i_A Do Q'))
    const reopened = good(openPdf(saved))
    record(
      'saved placements',
      [
        ['i_A', 90],
        ['i_B', 0],
      ],
      reopened
        .images()
        .map((image) => [
          image.id,
          Schema.decodeUnknownSync(Schema.Struct({ angle: byDefault(Schema.Finite, 0) }))(image).angle,
        ]),
    )
    await office.close()
    office = launch()
    await office.listen({ port })
    const back = connect(editor.on(office)),
      latest = await read(back)
    record('restart', [1, [rotated]], [latest.revision, inspect(latest)])
    const undo = good(await back.act('undo', { of: [change], changeId: editor.changeId() }))
    const undone = await read(back)
    record('undo', [2, [old], true], [undone.revision, inspect(undone), first === (await picture(back))])
    good(await back.act('undo', { of: [idIn(undo, 'change')], changeId: editor.changeId() }))
    const again = await read(back)
    record('redo', [3, [rotated]], [again.revision, inspect(again)])
    process.stdout.write('PDF_ROTATION_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}

it('L09 rotates a managed PDF image through the installed client and reopens the saved document [cap:PD-16] [cap:CMD-PDF-IMAGE-ROTATION]', async () => {
  await withInstalledClient(async (connect) => {
    expect((await compare('sdk', () => connect)).at(-1)).toEqual([3, [rotated]])
  })
}, 120_000)
it('L09 compares PDF image selection, editing, permissions and history over HTTP and MCP [cap:PD-16] [cap:CMD-PDF-IMAGE-ROTATION]', async () => {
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
