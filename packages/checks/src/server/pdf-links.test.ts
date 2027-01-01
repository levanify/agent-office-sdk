import { isRefusal, type OfficeActionClient } from '@office/core'
import { openPdf } from '@office/pdf'
import { it, expect } from 'vitest'
import { Schema } from 'effect'
import { linkedPdf } from './linked-pdf.cases.ts'
import { pdfEdits } from './pdf-edits.ts'
import { good, idIn } from './test-office.ts'

const link = Schema.Struct({ link: Schema.Struct({ target: Schema.Int, bounds: Schema.Array(Schema.Finite) }) })
const example = { edit: 'setLinkTarget', revision: 0, id: 'l_8g0R', target: 1 }
const set = { ...example, target: 3 }
function projected(target: number, source = 1) {
  return [
    ['l_8g0R', source, 100, 200, target, [20, 20, 60, 60]],
    ['l_10g0R', source, 100, 200, source + 2, [10, 0, 10, 10]],
  ]
}
function compare() {
  return pdfEdits(linkedPdf(), async ({ id, viewer, editor, peer, outsider, next, record, restart, download }) => {
    const details = { id, what: 'capabilities', place: 'pdf.setLinkTarget' } as const
    const discovery = await editor.act('fetch', details)
    expect(isRefusal(discovery)).toBe(false)
    const op = good(discovery).operations?.[0]
    record('link discovery', [example, 'allowed', 'editor', 1], [op?.example, op?.permission, op?.role, op?.version])
    record('viewer permission', 'denied', good(await viewer.act('fetch', details)).operations?.[0]?.permission)
    const ask = { id, what: 'object', place: 'pdf.links 1' } as const
    const read = async (who: OfficeActionClient, page = 1) =>
      good(await who.act('fetch', { ...ask, place: 'pdf.links ' + page }))
    const shown = (reply: Awaited<ReturnType<typeof read>>) =>
      reply.objects?.map(({ id: ref, pdf }) => {
        const { target, bounds } = Schema.decodeUnknownSync(link)(pdf).link
        return [ref, pdf?.page, pdf?.width, pdf?.height, target, bounds]
      })
    const based = (reply: Awaited<ReturnType<typeof read>>) => ({
      id,
      baseRevision: reply.revision,
      request: reply.request,
      seen: [reply.seen],
      changeId: next(),
    })
    const denied = (operation: string, expected: string, result: unknown) =>
      record(operation, expected, isRefusal(result) ? result.refused : 'accepted')
    record('visible rotated regions', projected(2), shown(await read(viewer)))
    record('no annotations', [], shown(await read(viewer, 3)))
    const first = good(await viewer.act('fetch', { ...ask, limit: 1 }))
    record('first region', projected(2).slice(0, 1), shown(first))
    record(
      'last region',
      projected(2).slice(1),
      shown(good(await viewer.act('fetch', { ...ask, after: Schema.decodeUnknownSync(Schema.String)(first.next) }))),
    )
    denied('other tenant', 'not_found', await outsider.act('fetch', ask))
    denied('malformed source', 'invalid', await editor.act('fetch', { ...ask, place: 'pdf.links 1x' }))
    denied('absent source', 'invalid', await editor.act('fetch', { ...ask, place: 'pdf.links 4' }))
    denied('viewer mutation', 'not_allowed', await viewer.act('edit', { ...based(await read(viewer)), edits: [set] }))
    const stale = await read(peer)
    for (const [name, why, bad] of [
      ['mismatch', 'changed_since', { revision: 1 }],
      ['invalid target', 'invalid', { target: 4 }],
      ['foreign link', 'deleted', { id: 'l_49g0R' }],
      ['web action', 'invalid', { target: 'https://example.com' }],
    ] as const) {
      denied(
        name,
        why,
        await editor.act('edit', { ...based(await read(editor)), edits: [set, { ...example, ...bad }] }),
      )
    }
    const before = await read(editor)
    record('atomic refusal', [0, projected(2)], [before.revision, shown(before)])
    const prepared = good(editor.prepare('edit', { ...based(before), edits: [set] }))
    const result = good(await prepared.send()),
      retry = good(await prepared.send()),
      change = idIn(result, 'change')
    record('retry', [1, 1, true], [result.revision, retry.revision, change === retry.change])
    record('summary', ['page 1', 'l_8g0R links to page 3'], [result.changes?.[0]?.place, result.changes?.[0]?.text])
    record('updated region', projected(3), shown(await read(viewer)))
    denied('competing writer', 'changed_since', await peer.act('edit', { ...based(stale), edits: [example] }))
    const saved = await download(editor, 'pdf')
    record(
      'saved annotation',
      true,
      saved.includes(
        '8 0 obj\n<< /Type /Annot /Subtype /Link /Rect [20 30 50 60] /Border [0 0 0] /Dest [5 0 R /Fit] >>',
      ),
    )
    const reader = good(openPdf(saved))
    record('reopened destination', '5 0 R', good(reader.navigate({ page: reader.links()[0]?.target ?? 0, zoom: 1 })).id)
    record('preserved bookmark', [{ title: 'Appendix', depth: 0, page: 3 }], good(reader.bookmarks()))
    record('unchanged original', true, (await download(editor, 'original')).equals(linkedPdf()))
    const mixed = good(
      await editor.act('edit', {
        ...based(await read(editor)),
        edits: [
          { edit: 'insertPage', after: null, size: { width: 72, height: 144 }, rotation: 0 },
          { ...example, revision: 1 },
        ],
      }),
    )
    record('prepended target', projected(1, 2), shown(await read(viewer, 2)))
    const back = await restart()
    record('restart', projected(1, 2), shown(await read(back, 2)))
    const undone = good(await back.act('undo', { of: [idIn(mixed, 'change')], changeId: next() }))
    record('mixed undo', projected(3), shown(await read(back)))
    const redone = good(await back.act('undo', { of: [idIn(undone, 'change')], changeId: next() }))
    record('mixed redo', projected(1, 2), shown(await read(back, 2)))
    good(await back.act('undo', { of: [idIn(redone, 'change')], changeId: next() }))
    good(await back.act('undo', { of: [change], changeId: next() }))
    record('original target', projected(2), shown(await read(back)))
  })
}
it('L09 retargets an imported link and preserves the original PDF region through the installed client [cap:PD-06] [cap:CMD-PDF-SET-LINK-TARGET]', async () => {
  expect((await compare().sdk()).at(-1)).toEqual(projected(2))
}, 120000)
it('L09 compares PDF link bounds, mixed destinations, isolation, restart and undo over HTTP and MCP [cap:PD-06] [cap:CMD-PDF-SET-LINK-TARGET]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 120000)
