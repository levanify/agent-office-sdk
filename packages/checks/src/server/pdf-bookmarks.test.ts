import { isRefusal, type OfficeActionClient } from '@office/core'
import { openPdf } from '@office/pdf'
import { it, expect } from 'vitest'
import { Schema } from 'effect'
import { bookmarkedPdf } from './bookmarked-pdf.cases.ts'
import { pdfEdits } from './pdf-edits.ts'
import { good, idIn } from './test-office.ts'
const original = [['Sales (US)', 0, 2, '4 0 R']]
const entries = [
  { title: 'Sales', depth: 0, page: 1 },
  { title: 'Margin', depth: 1, page: 2 },
  { title: 'Sales', depth: 0, page: 2 },
]
const expected = [
  ['Sales', 0, 1, '3 0 R'],
  ['Margin', 1, 2, '4 0 R'],
  ['Sales', 0, 2, '4 0 R'],
]
const bookmark = Schema.Struct({ bookmark: Schema.Struct({ title: Schema.String, depth: Schema.Finite }) })
const set = { edit: 'setBookmarks', revision: 0, entries }
function compare() {
  return pdfEdits(bookmarkedPdf(), async ({ id, viewer, editor, peer, outsider, next, record, restart, download }) => {
    const details = { id, what: 'capabilities', place: 'pdf.setBookmarks' } as const
    const first = await editor.act('fetch', details)
    record('bookmark discovery', false, isRefusal(first))
    const op = good(first).operations?.[0]
    record(
      'example',
      [
        { edit: 'setBookmarks', revision: 0, entries: [{ title: 'Introduction', page: 1, depth: 0 }] },
        'allowed',
        'editor',
      ],
      [op?.example, op?.permission, op?.role],
    )
    record('viewer permission', 'denied', good(await viewer.act('fetch', details)).operations?.[0]?.permission)
    const request = { id, what: 'object', place: 'pdf.bookmarks' } as const
    const read = async (who: OfficeActionClient) => good(await who.act('fetch', request))
    const before = await read(editor)
    const tree = (reply: typeof before) =>
      reply.objects?.map(({ id: ref, pdf }) => {
        const { title, depth } = Schema.decodeUnknownSync(bookmark)(pdf).bookmark
        return [title, depth, pdf?.page, ref]
      })
    const based = (reply: typeof before) => ({
      id,
      baseRevision: reply.revision,
      request: reply.request,
      seen: [reply.seen],
      changeId: next(),
    })
    record('escaped title', original, tree(before))
    const denied = (operation: string, expected: string, result: unknown) =>
      record(operation, expected, isRefusal(result) ? result.refused : 'accepted')
    denied('other tenant', 'not_found', await outsider.act('fetch', request))
    denied('viewer mutation', 'not_allowed', await viewer.act('edit', { ...based(await read(viewer)), edits: [set] }))
    const stale = await read(peer)
    for (const [name, why, bad] of [
      ['mismatch', 'changed_since', { revision: 1 }],
      ['orphan', 'invalid', { entries: [{ title: 'Detached', page: 1, depth: 1 }] }],
      ['missing', 'invalid', { entries: [{ title: 'Gone', page: 3, depth: 0 }] }],
      ['empty title', 'invalid', { entries: [{ title: ' ', page: 1, depth: 0 }] }],
    ] as const) {
      denied(name, why, await editor.act('edit', { ...based(await read(editor)), edits: [set, { ...set, ...bad }] }))
    }
    const prior = await read(editor)
    record('atomic refusal', [0, original], [prior.revision, tree(prior)])
    const prepared = good(editor.prepare('edit', { ...based(prior), edits: [set] }))
    const result = good(await prepared.send()),
      retry = good(await prepared.send()),
      change = idIn(result, 'change')
    record('retry', [1, 1, true], [result.revision, retry.revision, change === retry.change])
    record('summary', ['pdf.bookmarks', '3 bookmarks'], [result.changes?.[0]?.place, result.changes?.[0]?.text])
    record('viewer tree', expected, tree(await read(viewer)))
    const page = good(await viewer.act('fetch', { ...request, limit: 1 }))
    record('first entry', expected.slice(0, 1), tree(page))
    record(
      'remaining entries',
      expected.slice(1),
      tree(good(await viewer.act('fetch', { ...request, after: Schema.decodeUnknownSync(Schema.String)(page.next) }))),
    )
    denied(
      'conflicting outline',
      'changed_since',
      await peer.act('edit', { ...based(stale), edits: [{ ...set, entries: [] }] }),
    )
    const bytes = await download(editor, 'pdf')
    record('physical hierarchy', true, bytes.includes('/Parent 6 0 R /Dest [4 0 R /Fit]'))
    record('saved entries', entries, good(good(openPdf(bytes)).bookmarks()))
    record('unchanged original', true, (await download(editor, 'original')).equals(bookmarkedPdf()))
    const latest = await read(editor)
    const mixed = good(
      await editor.act('edit', {
        ...based(latest),
        edits: [
          { edit: 'insertPage', after: null, size: { width: 72, height: 144 }, rotation: 0 },
          {
            ...set,
            revision: 1,
            entries: [
              { title: 'Cover', page: 1, depth: 0 },
              { title: 'Appendix', page: 3, depth: 0 },
            ],
          },
        ],
      }),
    )
    const updated = tree(await read(editor))
    record(
      'mixed destinations',
      [
        ['Cover', 0, 1, '9 0 R'],
        ['Appendix', 0, 3, '4 0 R'],
      ],
      updated,
    )
    const back = await restart()
    record('restart', updated, tree(await read(back)))
    const undone = good(await back.act('undo', { of: [idIn(mixed, 'change')], changeId: next() }))
    record('mixed undo', expected, tree(await read(back)))
    record('page count restored', 2, good(openPdf(await download(back, 'pdf'))).count)
    const redone = good(await back.act('undo', { of: [idIn(undone, 'change')], changeId: next() }))
    record('mixed redo', updated, tree(await read(back)))
    good(await back.act('undo', { of: [idIn(redone, 'change')], changeId: next() }))
    good(await back.act('undo', { of: [change], changeId: next() }))
    record('restored original', original, tree(await read(back)))
  })
}
it('L09 replaces an imported PDF hierarchy with duplicate titles via the installed client [cap:PD-05] [cap:CMD-PDF-SET-BOOKMARKS]', async () => {
  expect((await compare().sdk()).at(-1)).toEqual(original)
}, 120000)
it('L09 compares PDF bookmark revision checks, atomic failures, restart and mixed undo over HTTP and MCP [cap:PD-05] [cap:CMD-PDF-SET-BOOKMARKS]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 120000)
