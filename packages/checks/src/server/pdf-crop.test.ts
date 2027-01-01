import { isRefusal, type OfficeActionClient } from '@office/core'
import { openPdf } from '@office/pdf'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { cropTrial } from './crop-trial.ts'
import { pdfEdits } from './pdf-edits.ts'
import { good, idIn } from './test-office.ts'

const clip = { x: 3, y: 0, width: 6, height: 12 }
const crop = { edit: 'imageCrop', object: 'i_C', clip }
const order = { edit: 'imageOrder', objects: ['i_C'], position: 'back' }
const details = Schema.Struct({ placement: Schema.Struct({ clip: Schema.optional(Schema.Unknown) }) })
function compare() {
  const bytes = cropTrial()
  return pdfEdits(bytes, async ({ id, editor, viewer, outsider, peer, next, record, restart, download }) => {
    for (const name of [crop.edit, order.edit]) {
      const query = { id, what: 'capabilities', place: 'pdf.' + name } as const
      const reply = await editor.act('fetch', query)
      expect(isRefusal(reply)).toBe(false)
      const entry = good(reply).operations?.[0]
      record(
        'crop discovery ' + name,
        ['editor', 1, 'allowed', 'denied'],
        [
          entry?.role,
          entry?.version,
          entry?.permission,
          good(await viewer.act('fetch', query)).operations?.[0]?.permission,
        ],
      )
    }
    const query = { id, what: 'object', place: 'pdf.images 1' } as const
    const read = async (who: OfficeActionClient) => good(await who.act('fetch', query))
    const original = await read(editor)
    const inspect = (view: typeof original) =>
      view.objects?.map((item) => [item.id, Schema.decodeUnknownSync(details)(item.pdf).placement.clip ?? null])
    const based = (view: typeof original) => ({
      id,
      baseRevision: view.revision,
      request: view.request,
      seen: [view.seen],
      changeId: next(),
    })
    const refused = (name: string, why: string, result: unknown) =>
      record(name, why, isRefusal(result) ? result.refused : 'accepted')
    const plain = [
      ['i_A', null],
      ['i_C', null],
    ]
    const cropped = [
      ['i_A', null],
      ['i_C', clip],
    ]
    const moved = [
      ['i_C', clip],
      ['i_A', null],
    ]
    record('original order', plain, inspect(original))
    record(
      'crop hints',
      true,
      good(await viewer.act('fetch', { id, what: 'outline' })).notes?.some(
        (note) => note.includes('imageCrop') && note.includes('imageOrder') && note.includes('recover'),
      ),
    )
    refused('other tenant', 'not_found', await outsider.act('fetch', query))
    for (const edit of [crop, order])
      refused(
        'viewer ' + edit.edit,
        'not_allowed',
        await viewer.act('edit', { ...based(await read(viewer)), edits: [edit] }),
      )
    for (const [name, why, bad] of [
      ['oversize', 'invalid', { ...crop, clip: { ...clip, height: 17 } }],
      ['unknown key', 'invalid', { ...crop, extra: 'x' }],
      ['not here', 'deleted', { ...crop, object: 'i_G' }],
      ['duplicate', 'invalid', { ...order, objects: ['i_C', 'i_C'] }],
      ['wrong page', 'invalid', { ...order, objects: ['i_C', 'i_B'] }],
      ['unknown placement', 'deleted', { ...order, objects: ['i_Z'] }],
    ] as const)
      refused(name, why, await editor.act('edit', { ...based(await read(editor)), edits: [bad] }))
    refused(
      'rollback',
      'deleted',
      await editor.act('edit', { ...based(await read(editor)), edits: [crop, { ...order, objects: ['i_Z'] }] }),
    )
    record('same after refusal', [plain, 0], [inspect(await read(viewer)), (await read(viewer)).revision])
    const stale = await read(peer)
    const request = good(editor.prepare('edit', { ...based(await read(editor)), edits: [crop] }))
    const result = good(await request.send())
    record('crop retry', [1, true], [result.revision, good(await request.send()).change === result.change])
    record(
      'crop summary',
      true,
      result.changes?.some((item) => item.text?.includes('6 × 12')),
    )
    record('crop placement', cropped, inspect(await read(viewer)))
    refused(
      'stale crop',
      'changed_since',
      await peer.act('edit', { ...based(stale), edits: [{ ...crop, clip: null }] }),
    )
    const picture = good(await viewer.act('fetch', { ...query, place: 'page 1' }))
    record('clipped selection', true, JSON.stringify(picture.objects?.[0]?.pdf?.images).includes('"clip"'))
    const old = await read(peer)
    const reorder = good(editor.prepare('edit', { ...based(await read(editor)), edits: [order] }))
    const updated = good(await reorder.send())
    record('order retry', [2, true], [updated.revision, good(await reorder.send()).change === updated.change])
    record(
      'order summary',
      true,
      updated.changes?.some((item) => item.text?.includes('Paint order')),
    )
    refused(
      'stale order',
      'changed_since',
      await peer.act('edit', { ...based(old), edits: [{ ...order, position: 'front' }] }),
    )
    record('paint sequence', moved, inspect(await read(viewer)))
    record(
      'both changes',
      ['imageCrop', 'imageOrder'],
      good(await editor.act('fetch', { id, what: 'comparison', since: 0 }))
        .differences?.map((item) => item.category)
        .sort(),
    )
    const again = await restart()
    record('reopen', moved, inspect(await read(again)))
    const saved = await download(again, 'pdf')
    const body = saved.toString('latin1')
    record(
      'physical order and scoped mask',
      [true, true, 1],
      [
        body.includes('cm 0.25 0.25 0.5 0.75 re W n /i_C Do Q'),
        body.indexOf('/i_C Do Q') < body.indexOf('/i_A Do Q'),
        body.match(/\/Subtype \/Image\b/g)?.length,
      ],
    )
    const printed = good(good(openPdf(saved)).render({ page: 1, intent: 'print' }))
    record(
      'rotated page hit order',
      ['i_A', 'i_C', true],
      [printed.imageAt(60, 68), printed.imageAt(48, 68), printed.imageAt(48, 51) === undefined],
    )
    const undo = async (change: string) =>
      idIn(good(await again.act('undo', { of: [change], changeId: next() })), 'change')
    const restore = await undo(idIn(updated, 'change'))
    record('undo order', cropped, inspect(await read(again)))
    const replay = await undo(restore)
    record('redo order', moved, inspect(await read(again)))
    await undo(replay)
    const clear = await undo(idIn(result, 'change'))
    record('undo crop', plain, inspect(await read(again)))
    await undo(clear)
    record('redo crop', cropped, inspect(await read(again)))
    good(await again.act('edit', { ...based(await read(again)), edits: [{ ...crop, clip: null }] }))
    record('clear', plain, inspect(await read(again)))
    record('original retained', true, (await download(again, 'original')).equals(Buffer.from(bytes)))
  })
}
it('L09 crops and reorders one PDF picture through the installed client with recovery and refusal [cap:PD-17] [cap:PD-18] [cap:CMD-PDF-IMAGE-CROP] [cap:CMD-PDF-IMAGE-ORDER]', async () => {
  expect((await compare().sdk()).at(-1)).toBe(true)
}, 120000)
it('L09 checks clipped picture order, permissions, physical export, restart and undo over HTTP and MCP [cap:PD-17] [cap:PD-18] [cap:CMD-PDF-IMAGE-CROP] [cap:CMD-PDF-IMAGE-ORDER]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 120000)
