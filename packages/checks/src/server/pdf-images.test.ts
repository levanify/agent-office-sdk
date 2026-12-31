import { isRefusal, type OfficeActionClient } from '@office/core'
import { openPdf } from '@office/pdf'
import { pdfPages } from '@office/server'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { pdfEdits, pdfPlace } from './pdf-edits.ts'
import { placedPdf } from './placed-pdf.cases.ts'
import { storyPdf } from './story-pdf.cases.ts'
import { sent } from './changed-in-office.ts'
import { company, good, idIn, openOffice } from './test-office.ts'
const pixels = { width: 12, height: 16 }
const box = { x: 12, y: 10, width: 24, height: 32 }
const first = { edit: 'insertImage', id: 'i_A', page: 1, box }
const nextBox = { ...box, x: 80 }
const move = { edit: 'setImageBounds', id: 'i_A', box: { x: 30, y: 20, width: 36, height: 48 } }
const geometry = Schema.Struct({ placement: Schema.Unknown })
function scan() {
  const data = good(good(openPdf(placedPdf())).render({ page: 1 }))
    .media.values()
    .next().value?.bytes
  if (data === undefined) throw Error('Expected a fixture image')
  return Buffer.from(data)
}
function compare() {
  return pdfEdits(storyPdf(), async ({ id, editor, viewer, outsider, peer, next, record, restart, download }) => {
    for (const name of [first.edit, move.edit]) {
      const ask = { id, what: 'capabilities', place: 'pdf.' + name } as const
      const reply = await editor.act('fetch', ask)
      expect(isRefusal(reply)).toBe(false)
      const operation = good(reply).operations?.[0]
      record(
        'image discovery ' + name,
        ['editor', 1, 'allowed', 'denied'],
        [
          operation?.role,
          operation?.version,
          operation?.permission,
          good(await viewer.act('fetch', ask)).operations?.[0]?.permission,
        ],
      )
    }
    const query = { id, what: 'object', place: 'pdf.images 1' } as const
    const read = async (who: OfficeActionClient) => good(await who.act('fetch', query))
    const blank = await read(editor)
    const inspect = (value: typeof blank) =>
      value.objects?.map((item) => [item.id, Schema.decodeUnknownSync(geometry)(item.pdf).placement])
    const based = (on: typeof blank) => ({
      id,
      baseRevision: on.revision,
      request: on.request,
      seen: [on.seen],
      changeId: next(),
    })
    const refused = (name: string, reason: string, result: unknown) =>
      record(name, reason, isRefusal(result) ? result.refused : 'accepted')
    const upload = async (who: OfficeActionClient, data: Buffer) => {
      const reply = good(await who.act('upload', { name: 'Scan.jpg', size: data.length, changeId: next() }))
      const sent = await fetch(idIn(reply, 'url'), {
        method: 'PUT',
        body: new Uint8Array(data),
        headers: { 'content-type': 'application/octet-stream' },
      })
      expect(sent.status).toBe(200)
      return idIn(reply, 'uploadId')
    }
    record('no images', [], inspect(blank))
    record(
      'image hints',
      true,
      good(await viewer.act('fetch', { id, what: 'outline' })).notes?.some(
        (note) => note.includes(query.place) && note.includes(first.edit) && note.includes(move.edit),
      ),
    )
    refused('other tenant', 'not_found', await outsider.act('fetch', query))
    refused('invalid page', 'invalid', await editor.act('fetch', { ...query, place: 'pdf.images 9' }))
    const asset = await upload(editor, scan())
    const insert = { ...first, asset }
    const second = { ...insert, id: 'i_B', box: nextBox }
    const invalid = await upload(editor, scan().subarray(0, -2))
    const foreign = await upload(outsider, scan())
    for (const edit of [insert, move])
      refused(
        'viewer ' + edit.edit,
        'not_allowed',
        await viewer.act('edit', { ...based(await read(viewer)), edits: [edit] }),
      )
    refused('different uploader', 'deleted', await peer.act('edit', { ...based(await read(peer)), edits: [insert] }))
    for (const [name, why, bad] of [
      ['foreign handle', 'deleted', { ...insert, asset: foreign }],
      ['incomplete scan', 'unsupported', { ...insert, asset: invalid }],
      ['unsupported artwork', 'unsupported', { ...insert, page: 2 }],
      ['outside crop', 'invalid', { ...insert, box: { ...box, x: 177 } }],
      ['missing image', 'deleted', move],
      ['negative coordinate', 'invalid', { ...move, box: { ...box, x: -1 } }],
    ] as const)
      refused(name, why, await editor.act('edit', { ...based(await read(editor)), edits: [bad] }))
    refused(
      'mixed rollback',
      'changed_since',
      await editor.act('edit', { ...based(await read(editor)), edits: [insert, { ...insert, box: nextBox }] }),
    )
    record('no partial write', 0, (await read(editor)).revision)
    const request = good(editor.prepare('edit', { ...based(await read(editor)), edits: [insert, second] }))
    const result = good(await request.send())
    record('two placements once', [1, true], [result.revision, good(await request.send()).change === result.change])
    const placed = [
      ['i_A', { box, pixels, angle: 0 }],
      ['i_B', { box: nextBox, pixels, angle: 0 }],
    ]
    const viewed = await read(viewer)
    record('viewer placements', placed, inspect(viewed))
    const one = good(await viewer.act('fetch', { ...query, limit: 1 }))
    const two = good(await viewer.act('fetch', { ...query, limit: 1, after: one.next }))
    record('paged order', [placed[0], placed[1], true], [inspect(one)?.[0], inspect(two)?.[0], two.next === undefined])
    const details = JSON.stringify([result, viewed])
    record(
      'opaque data',
      [false, false],
      [details.includes(asset), details.includes(scan().toString('base64').slice(0, 48))],
    )
    const changed = good(await editor.act('fetch', { id, what: 'comparison', since: 0 }))
    record(
      'insertion categories',
      ['insertImage', 'insertImage'],
      changed.differences?.map((entry) => entry.category),
    )
    const before = await download(editor, 'pdf')
    record(
      'one stored JPEG',
      [1, true, true, false],
      [
        before.toString('latin1').match(/\/Subtype \/Image\b/g)?.length,
        before.includes('/Width 12 /Height 16'),
        before.includes(scan()),
        before.includes(asset),
      ],
    )
    const stale = await read(peer)
    const resize = good(editor.prepare('edit', { ...based(await read(editor)), edits: [move] }))
    const updated = good(await resize.send())
    record('move retry', [2, true], [updated.revision, good(await resize.send()).change === updated.change])
    refused(
      'competing move',
      'changed_since',
      await peer.act('edit', { ...based(stale), edits: [{ ...move, box: { ...box, x: 45 } }] }),
    )
    const after = [['i_A', { box: move.box, pixels, angle: 0 }], placed[1]]
    record(
      'resize summary',
      true,
      updated.changes?.some((place) => place.text?.includes('36') && place.text.includes('48')),
    )
    record(
      'comparison',
      ['setImageBounds'],
      good(await editor.act('fetch', { id, what: 'comparison', since: 1 })).differences?.map((item) => item.category),
    )
    record('unchanged other placement', after, inspect(await read(viewer)))
    const again = await restart()
    record('restart', after, inspect(await read(again)))
    const pdf = await download(again, 'pdf')
    record(
      'physical coordinates',
      [true, true, true],
      [
        pdf.includes('q 36 0 0 48 30 32 cm /i_A Do Q'),
        pdf.includes('q 24 0 0 32 80 58 cm /i_B Do Q'),
        pdf.includes('1 0 0 rg 12 10 35 40 re f'),
      ],
    )
    const undo = async (change: string) =>
      idIn(good(await again.act('undo', { of: [change], changeId: next() })), 'change')
    const restored = await undo(idIn(updated, 'change'))
    record('bounds undo', placed, inspect(await read(again)))
    const redone = await undo(restored)
    record('bounds redo', after, inspect(await read(again)))
    await undo(redone)
    const erased = await undo(idIn(result, 'change'))
    const removed = await download(again, 'pdf')
    record(
      'no orphan JPEG',
      [[], false, false],
      [inspect(await read(again)), removed.includes(scan()), removed.includes('/AOImages')],
    )
    await undo(erased)
    record('reused stored bytes', placed, inspect(await read(again)))
    record('original unchanged', true, (await download(again, 'original')).equals(storyPdf()))
  })
}
it('L09 inserts one JPEG twice and moves one PDF placement through the installed client [cap:PD-14] [cap:PD-15] [cap:CMD-PDF-INSERT-IMAGE] [cap:CMD-PDF-SET-IMAGE-BOUNDS]', async () => {
  expect((await compare().sdk()).at(-1)).toBe(true)
}, 120000)
it('L09 compares PDF placement discovery, uploader isolation, bounds, export and reversal over HTTP and MCP [cap:PD-14] [cap:PD-15] [cap:CMD-PDF-INSERT-IMAGE] [cap:CMD-PDF-SET-IMAGE-BOUNDS]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 120000)
it('L09 refuses a cleaned upload while keeping PDF image movement and history independent of its lifetime [cap:PD-14] [cap:PD-15] [cap:CMD-PDF-INSERT-IMAGE] [cap:CMD-PDF-SET-IMAGE-BOUNDS]', async () => {
  const { place, port } = await pdfPlace()
  const office = openOffice(place, { types: [pdfPages()], origin: 'http://127.0.0.1:' + port })
  try {
    await office.listen({ port })
    const { boss, shared } = await company(office, 'album')
    const id = idIn(
      await boss.do('create', {
        type: 'pdf',
        title: 'Album',
        in: shared,
        from: await sent(boss, 'Album.pdf', storyPdf()),
      }),
    )
    const asset = await sent(boss, 'Study.jpg', scan())
    const inserted = await boss.tryEdit(id, [{ ...first, asset }])
    expect(isRefusal(inserted)).toBe(false)
    await place.database.ask(
      "update upload set arrived_at = arrived_at - interval '2 days', ends_at = ends_at - interval '2 days' where id = $1",
      [asset],
    )
    await office.care.clean()
    expect(await boss.tryEdit(id, [{ ...first, id: 'i_B', asset }])).toHaveProperty('refused', 'deleted')
    await boss.edit(id, [move])
    expect((await boss.read(id, { what: 'object', place: 'pdf.images 1' }))['objects']).toMatchObject([
      { id: 'i_A', pdf: { placement: { box: move.box } } },
    ])
  } finally {
    await office.close()
    await place.drop()
  }
}, 120000)
it('L09 scales a turned image on a cropped rotated PDF page without moving its other use [cap:PD-15] [cap:CMD-PDF-SET-IMAGE-BOUNDS]', async () => {
  const { place, port } = await pdfPlace()
  const office = openOffice(place, { types: [pdfPages()], origin: 'http://127.0.0.1:' + port })
  try {
    await office.listen({ port })
    const { boss, shared } = await company(office, 'crop')
    const id = idIn(
      await boss.do('create', {
        type: 'pdf',
        title: 'Turning',
        in: shared,
        from: await sent(boss, 'Turning.pdf', placedPdf()),
      }),
    )
    await boss.edit(id, [{ edit: 'imageRotation', object: 'i_A', angle: 90, origin: 'center' }])
    const box = { x: 155, y: 31, width: 36, height: 48 }
    const change = await boss.tryEdit(id, [{ ...move, box }])
    expect(isRefusal(change)).toBe(false)
    expect(await boss.tryEdit(id, [{ ...move, box: { ...box, x: 162 } }])).toHaveProperty('refused', 'invalid')
    const at = async (place: string) => (await boss.read(id, { what: 'object', place }))['objects']
    expect(await at('pdf.images 1')).toMatchObject([{ id: 'i_A', pdf: { placement: { box, pixels, angle: 90 } } }])
    expect(await at('page 1')).toMatchObject([{ pdf: { images: [{ id: 'i_A', matrix: [-36, 0, 0, -48, 63, 197] }] } }])
    expect(await at('pdf.images 2')).toMatchObject([
      { id: 'i_B', pdf: { placement: { box: { x: 40, y: 30, width: 60, height: 20 }, pixels, angle: 0 } } },
    ])
  } finally {
    await office.close()
    await place.drop()
  }
}, 120000)
