import { isRefusal, type OfficeActionClient } from '@office/core'
import { openPdf } from '@office/pdf'
import { expect, it } from 'vitest'
import { pdfEdits } from './pdf-edits.ts'
import { placedPdf } from './placed-pdf.cases.ts'
import { good, idIn } from './test-office.ts'

const running = {
  edit: 'pageFurniture',
  pages: 'all',
  header: 'Office',
  footer: 'Page {page}/{pages}',
  number: { start: 1, padding: 2 },
}
const insert = { edit: 'insertPage', after: '3 0 R', size: { width: 200, height: 100 }, rotation: 0 }
function compare() {
  return pdfEdits(placedPdf(), async ({ id, editor, viewer, outsider, peer, next, restart, download, record }) => {
    const ask = { id, what: 'object', place: 'pdf.pages' } as const
    const read = async (who: OfficeActionClient) => good(await who.act('fetch', ask))
    const labels = async (who: OfficeActionClient) =>
      (await read(who)).objects?.map((item) => item.pdf?.arrangement?.running?.footer ?? '')
    const based = async (who: OfficeActionClient) => {
      const page = await read(who)
      return {
        id,
        baseRevision: page.revision,
        exactRevision: true,
        request: page.request,
        seen: [page.seen],
        changeId: next(),
      }
    }
    const denied = (name: string, expected: string, result: unknown) =>
      record(name, expected, isRefusal(result) ? result.refused : 'accepted')
    const target = { id, what: 'capabilities', place: 'pdf.pageFurniture' } as const
    const operation = good(await editor.act('fetch', target)).operations?.[0]
    record(
      'discovery',
      ['pdf.pageFurniture', 'editor', 'allowed'],
      [operation?.id, operation?.role, operation?.permission],
    )
    record('viewer operation', 'denied', good(await viewer.act('fetch', target)).operations?.[0]?.permission)
    denied('viewer', 'not_allowed', await viewer.act('edit', { ...(await based(viewer)), edits: [running] }))
    denied('tenant', 'not_found', await outsider.act('fetch', ask))
    denied(
      'absent page',
      'deleted',
      await editor.act('edit', { ...(await based(editor)), edits: [{ ...running, pages: ['998 0 R'] }] }),
    )
    denied(
      'bad token',
      'invalid',
      await editor.act('edit', { ...(await based(editor)), edits: [{ ...running, footer: '{wrong}' }] }),
    )
    denied(
      'mixed refusal',
      'invalid',
      await editor.act('edit', {
        ...(await based(editor)),
        edits: [insert, { ...running, pages: ['3 0 R', '3 0 R'] }],
      }),
    )
    record('no partial insertion', ['', ''], await labels(viewer))
    const stale = await based(peer)
    const start = await based(editor)
    const request = good(editor.prepare('edit', { ...start, edits: [running] }))
    const first = good(await request.send())
    record('retry', true, first.change !== undefined && first.change === good(await request.send()).change)
    record('summary', true, (first.changes?.length ?? 0) > 0)
    const before = ['Page 01/2', 'Page 02/2']
    const after = ['Page 01/3', 'Page 02/3', 'Page 03/3']
    record('two pages', before, await labels(viewer))
    denied('stale template', 'changed_since', await peer.act('edit', { ...stale, edits: [running] }))
    const delta = good(await editor.act('fetch', { id, what: 'comparison', since: start.baseRevision }))
    record('comparison', true, delta.differences?.some((d) => d.category === 'pageFurniture') === true)
    const add = good(await editor.act('edit', { ...(await based(editor)), edits: [insert] }))
    record('renumbered', after, await labels(viewer))
    const bytes = await download(editor, 'pdf')
    const doc = good(openPdf(bytes))
    record('saved count', 3, doc.count)
    record(
      'saved placement pages',
      [1, 3],
      doc.images().map((p) => p.page),
    )
    record('saved text', true, bytes.includes('(Page 03/3) Tj'))
    const undo = good(await editor.act('undo', { of: [idIn(add, 'change')], changeId: next() }))
    record('undo insertion', before, await labels(viewer))
    good(await editor.act('undo', { of: [idIn(undo, 'change')], changeId: next() }))
    record('redo insertion', after, await labels(viewer))
    const remove = good(
      await editor.act('edit', { ...(await based(editor)), edits: [{ ...running, header: '', footer: '' }] }),
    )
    record('remove', ['', '', ''], await labels(viewer))
    good(await editor.act('undo', { of: [idIn(remove, 'change')], changeId: next() }))
    record('undo removal', after, await labels(viewer))
    record('untouched source', true, (await download(editor, 'original')).equals(placedPdf()))
    record('restart', after, await labels(await restart()))
  })
}
it('L09 persists running PDF text and counters after page insertion through the installed client [cap:PD-26] [cap:CMD-PDF-PAGE-FURNITURE]', async () => {
  expect((await compare().sdk()).at(-1)).toEqual(['Page 01/3', 'Page 02/3', 'Page 03/3'])
}, 180_000)
it('L09 compares PDF page counters, roles, retry and undo on HTTP and MCP [cap:PD-26] [cap:CMD-PDF-PAGE-FURNITURE]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 240_000)
