import { isRefusal, type OfficeActionClient } from '@office/core'
import { openPdf, pdfRender } from '@office/pdf'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { layeredPdf } from './layered-pdf.cases.ts'
import { pdfEdits } from './pdf-edits.ts'
import { good, idIn } from './test-office.ts'
const example = { edit: 'setLayer', revision: 0, id: 'g_5g0R', view: true, print: false }
const proof = { id: 'g_5g0R', name: 'Proof', view: true, print: false, order: 1, locked: false }
const detail = { id: 'g_6g0R', name: 'Detail', view: false, print: true, order: 2, locked: false }
const stamp = { id: 'g_7g0R', name: 'Stamp', view: true, print: true, order: 3, locked: true }
const before = [proof, detail, stamp]
const after = [
  { ...detail, view: true, print: false, order: 1 },
  { ...proof, view: false, print: true, order: 2 },
  stamp,
]
const observed = Schema.Struct({
  pdfLayer: Schema.Struct({
    name: Schema.String,
    view: Schema.Boolean,
    print: Schema.Boolean,
    order: Schema.Int,
    locked: Schema.Boolean,
  }),
})
function compare() {
  return pdfEdits(layeredPdf(), async ({ id, editor, viewer, outsider, peer, next, record, download, restart }) => {
    const capabilities = { id, what: 'capabilities', place: 'pdf.setLayer' } as const
    const discovery = await editor.act('fetch', capabilities)
    expect(isRefusal(discovery)).toBe(false)
    const op = good(discovery).operations?.[0]
    record('layer discovery', [example, 'allowed', 'editor', 1], [op?.example, op?.permission, op?.role, op?.version])
    record('viewer discovery', 'denied', good(await viewer.act('fetch', capabilities)).operations?.[0]?.permission)
    record(
      'layer guide',
      true,
      good(await viewer.act('fetch', { id, what: 'outline' })).notes?.some((note) => note.includes('pdf.layers')),
    )
    const ask = { id, what: 'object', place: 'pdf.layers' } as const
    const read = async (who: OfficeActionClient) => good(await who.act('fetch', ask))
    const snapshot = await read(editor)
    const shown = (reply: typeof snapshot) =>
      reply.objects?.map((item) => ({ id: item.id, ...Schema.decodeUnknownSync(observed)(item).pdfLayer }))
    const based = (reply: typeof snapshot) => ({
      id,
      baseRevision: reply.revision,
      request: reply.request,
      seen: [reply.seen],
      changeId: next(),
    })
    const denied = (operation: string, expected: string, result: unknown) =>
      record(operation, expected, isRefusal(result) ? result.refused : 'accepted')
    const show = { ...example, id: detail.id, order: 1 }
    const hide = { ...example, view: false, print: true }
    record('screen and print settings', before, shown(snapshot))
    const first = good(await viewer.act('fetch', { ...ask, limit: 1 }))
    if (first.next === undefined) throw Error('No continuation for hidden layers')
    record(
      'continued groups',
      [[proof], [detail, stamp]],
      [shown(first), shown(good(await viewer.act('fetch', { ...ask, after: first.next })))],
    )
    denied('unknown continuation', 'changed_since', await viewer.act('fetch', { ...ask, after: '4' }))
    denied('wrong layer request', 'invalid', await viewer.act('fetch', { ...ask, what: 'content' }))
    denied('other tenant', 'not_found', await outsider.act('fetch', ask))
    denied('viewer', 'not_allowed', await viewer.act('edit', { ...based(await read(viewer)), edits: [show] }))
    for (const [op, reason, bad] of [
      ['lock', 'not_allowed', { ...example, id: stamp.id }],
      ['position', 'invalid', { ...example, order: 4 }],
      ['missing', 'deleted', { ...example, id: 'g_21g0R' }],
      ['empty choice', 'invalid', { edit: 'setLayer', revision: 0, id: proof.id }],
      ['mismatched revision', 'changed_since', { ...example, revision: 1 }],
    ] as const)
      denied(op, reason, await editor.act('edit', { ...based(await read(editor)), edits: [show, bad] }))
    const stale = await read(peer)
    record('atomic rollback', [0, before], [stale.revision, shown(stale)])
    const picture = async (who: OfficeActionClient, intent: 'view' | 'print') =>
      good(await who.act('fetch', { id, ...good(pdfRender({ page: 1, intent })) })).picture
    const original = await picture(viewer, 'view'),
      printed = await picture(viewer, 'print')
    record(
      'different original pixels',
      true,
      typeof original === 'string' && typeof printed === 'string' && original !== printed,
    )
    const request = good(editor.prepare('edit', { ...based(await read(editor)), edits: [show, hide] }))
    const result = good(await request.send()),
      retry = good(await request.send()),
      change = idIn(result, 'change')
    record('retry', [1, 1, true], [result.revision, retry.revision, retry.change === change])
    denied('stale order', 'changed_since', await peer.act('edit', { ...based(stale), edits: [show] }))
    record('ordered settings', after, shown(await read(viewer)))
    record(
      'different screen and print after save',
      [true, true],
      [(await picture(viewer, 'view')) === printed, (await picture(viewer, 'print')) === original],
    )
    const differences = good(await editor.act('fetch', { id, what: 'comparison', since: 0 })).differences
    record(
      'layer differences',
      [
        [detail.id, 'setLayer'],
        [proof.id, 'setLayer'],
      ],
      differences?.map((item) => [item.place, item.category]),
    )
    const saved = await download(editor, 'pdf')
    record(
      'native order and locks',
      true,
      saved.includes('/Order [6 0 R 5 0 R 7 0 R]') &&
        saved.includes('/OFF [5 0 R]') &&
        saved.includes('/Locked [7 0 R]'),
    )
    record('editable groups', after, good(openPdf(saved)).layers())
    record('original preserved', true, (await download(editor, 'original')).equals(layeredPdf()))
    const back = await restart()
    record('restart', after, shown(await read(back)))
    const undo = good(await back.act('undo', { of: [change], changeId: next() }))
    record(
      'undo',
      [before, true, true],
      [shown(await read(back)), original === (await picture(back, 'view')), printed === (await picture(back, 'print'))],
    )
    good(await back.act('undo', { of: [idIn(undo, 'change')], changeId: next() }))
    record('redo', after, shown(await read(back)))
  })
}
it('L09 edits hidden and visible PDF layers with separate print settings and a locked stamp through the installed client [cap:PD-07] [cap:CMD-PDF-SET-LAYER]', async () => {
  expect((await compare().sdk()).at(-1)).toEqual(after)
}, 120000)
it('L09 compares PDF layer visibility, order, access, saved pixels and undo through HTTP and MCP [cap:PD-07] [cap:CMD-PDF-SET-LAYER]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 120000)
