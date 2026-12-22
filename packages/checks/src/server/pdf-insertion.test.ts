import { isRefusal, type OfficeActionClient } from '@office/core'
import { openPdf } from '@office/pdf'
import { expect, it } from 'vitest'
import { pdfEdits } from './pdf-edits.ts'
import { placedPdf } from './placed-pdf.cases.ts'
import { good, idIn } from './test-office.ts'

const insert = { edit: 'insertPage', after: '3 0 R', size: { width: 612, height: 792 }, rotation: 0 }
const prior = ['3 0 R', '4 0 R']
const added = ['3 0 R', '8 0 R', '4 0 R']
function compare() {
  return pdfEdits(placedPdf(), async ({ id, editor, viewer, peer, outsider, restart, record, next, download }) => {
    const capabilities = { id, what: 'capabilities', place: 'pdf.insertPage' } as const
    const op = good(await editor.act('fetch', capabilities)).operations?.[0]
    record('discovery', [insert, 'allowed', 'editor', 1], [op?.example, op?.permission, op?.role, op?.version])
    record('viewer discovery', 'denied', good(await viewer.act('fetch', capabilities)).operations?.[0]?.permission)
    const ask = { id, what: 'outline' } as const
    const read = async (who: OfficeActionClient) => good(await who.act('fetch', ask))
    const first = await read(editor)
    const state = (reply: typeof first) => [reply.revision, reply.outline?.map((page) => page.id)]
    const based = (reply: typeof first) => ({
      id,
      baseRevision: reply.revision,
      request: reply.request,
      seen: [reply.seen],
      changeId: next(),
    })
    const denied = (operation: string, expected: string, result: unknown) =>
      record(operation, expected, isRefusal(result) ? result.refused : 'accepted')
    denied(
      'viewer insertion',
      'not_allowed',
      await viewer.act('edit', { ...based(await read(viewer)), edits: [insert] }),
    )
    denied('other tenant', 'not_found', await outsider.act('fetch', capabilities))
    for (const [name, why, bad] of [
      ['invalid size', 'invalid', { size: { width: 0, height: 10 } }],
      ['invalid turn', 'invalid', { rotation: 45 }],
      ['missing page', 'deleted', { after: '77 0 R' }],
    ] as const) {
      denied(
        name,
        why,
        await editor.act('edit', { ...based(await read(editor)), edits: [insert, { ...insert, ...bad }] }),
      )
    }
    const stale = await read(peer),
      before = await read(editor)
    record('atomic refusals', [0, prior], state(before))
    const request = good(editor.prepare('edit', { ...based(before), edits: [insert] }))
    const result = good(await request.send()),
      change = idIn(result, 'change')
    record('change summary', ['page 2', 'Inserted 8 0 R'], [result.changes?.[0]?.place, result.changes?.[0]?.text])
    const compared = good(await editor.act('fetch', { id, what: 'comparison', since: 0 }))
    record(
      'saved comparison',
      [{ place: 'page 2', category: 'insertPage', detail: 'Inserted 8 0 R' }],
      compared.differences,
    )
    const retry = good(await request.send())
    record('retry', [1, 1, true], [result.revision, retry.revision, retry.change === change])
    denied(
      'concurrent insertion',
      'changed_since',
      await peer.act('edit', { ...based(stale), edits: [{ ...insert, after: null }] }),
    )
    record('ordered stable references', [1, added], state(await read(viewer)))
    const page = good(await viewer.act('fetch', { id, what: 'object', place: 'page 2' })).objects?.[0]
    record('inserted dimensions', ['8 0 R', 612, 792], [page?.id, page?.pdf?.width, page?.pdf?.height])
    const saved = await download(editor, 'pdf')
    record('stored kids', true, saved.includes('/Kids [3 0 R 8 0 R 4 0 R]'))
    record('original preserved', true, (await download(editor, 'original')).equals(placedPdf()))
    const reopened = good(openPdf(saved))
    record(
      'images anchored',
      [
        [1, 'i_A'],
        [3, 'i_B'],
      ],
      reopened.images().map((item) => [item.page, item.id]),
    )
    const back = await restart()
    record('restart', [1, added], state(await read(back)))
    const undo = good(await back.act('undo', { of: [change], changeId: next() }))
    record('undo', [2, prior], state(await read(back)))
    good(await back.act('undo', { of: [idIn(undo, 'change')], changeId: next() }))
    record('redo', [3, added], state(await read(back)))
  })
}

it('L09 inserts a blank page through the installed client and reopens its unchanged neighboring PDF images [cap:PD-19] [cap:CMD-PDF-INSERT-PAGE]', async () => {
  expect((await compare().sdk()).at(-1)).toEqual([3, added])
}, 120_000)
it('L09 compares inserted PDF page references, permissions, retry, competing writes and undo over HTTP and MCP [cap:PD-19] [cap:CMD-PDF-INSERT-PAGE]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 120_000)
