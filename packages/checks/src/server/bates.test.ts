import { isRefusal, type OfficeActionClient } from '@office/core'
import { openPdf } from '@office/pdf'
import { expect, it } from 'vitest'
import { pdfEdits } from './pdf-edits.ts'
import { placedPdf } from './placed-pdf.cases.ts'
import { good, idIn } from './test-office.ts'

const command = { edit: 'bates', pages: 'all', prefix: 'DOC-', start: 99, padding: 4 }
function compare() {
  return pdfEdits(placedPdf(), async ({ id, editor, viewer, outsider, peer, next, restart, download, record }) => {
    const ask = { id, what: 'object', place: 'pdf.pages' } as const
    const read = async (who: OfficeActionClient, file = id) => good(await who.act('fetch', { ...ask, id: file }))
    const labels = async (who: OfficeActionClient, file = id) =>
      (await read(who, file)).objects?.map((item) => item.pdf?.arrangement?.bates ?? '')
    const based = async (who: OfficeActionClient, file = id) => {
      const page = await read(who, file)
      return {
        id: file,
        baseRevision: page.revision,
        exactRevision: true,
        request: page.request,
        seen: [page.seen],
        changeId: next(),
      }
    }
    const denied = (name: string, expected: string, result: unknown) =>
      record(name, expected, isRefusal(result) ? result.refused : 'accepted')
    const target = { id, what: 'capabilities', place: 'pdf.bates' } as const
    const op = good(await editor.act('fetch', target)).operations?.[0]
    record('discovery', ['pdf.bates', 'editor', 'allowed'], [op?.id, op?.role, op?.permission])
    record('viewer operation', 'denied', good(await viewer.act('fetch', target)).operations?.[0]?.permission)
    denied('viewer', 'not_allowed', await viewer.act('edit', { ...(await based(viewer)), edits: [command] }))
    denied('tenant', 'not_found', await outsider.act('fetch', ask))
    denied(
      'missing',
      'deleted',
      await editor.act('edit', { ...(await based(editor)), edits: [{ ...command, pages: ['771 0 R'] }] }),
    )
    denied(
      'padding',
      'invalid',
      await editor.act('edit', { ...(await based(editor)), edits: [{ ...command, padding: 0 }] }),
    )
    const copy = (title: string) => editor.act('create', { type: 'pdf', from: id, title, changeId: next() })
    const second = idIn(good(await copy('Second')))
    const third = idIn(good(await copy('Third')))
    const fourth = idIn(good(await copy('Fourth')))
    const stale = await based(peer)
    const start = await based(editor)
    const request = good(editor.prepare('edit', { ...start, edits: [command] }))
    const saved = good(await request.send())
    record('retry', true, saved.change !== undefined && saved.change === good(await request.send()).change)
    record('summary', true, (saved.changes?.length ?? 0) > 0)
    const before = ['DOC-0099', 'DOC-0100'],
      after = ['DOC-0101', 'DOC-0102']
    record('first batch', before, await labels(viewer))
    denied('stale', 'changed_since', await peer.act('edit', { ...stale, edits: [command] }))
    denied(
      'repeat allocation',
      'changed_since',
      await editor.act('edit', { ...(await based(editor)), edits: [command] }),
    )
    const delta = good(await editor.act('fetch', { id, what: 'comparison', since: start.baseRevision }))
    record('comparison', true, delta.differences?.some((item) => item.category === 'bates') === true)
    denied('copy collision', 'changed_since', await copy('Duplicate'))
    denied(
      'overlap',
      'changed_since',
      await editor.act('edit', { ...(await based(editor, second)), edits: [{ ...command, start: 100 }] }),
    )
    record('rollback', ['', ''], await labels(editor, second))
    const following = { ...command, start: 101 }
    const assigned = good(await editor.act('edit', { ...(await based(editor, second)), edits: [following] }))
    record('next file', after, await labels(editor, second))
    const undo = good(await editor.act('undo', { of: [idIn(assigned, 'change')], changeId: next() }))
    record('undo', ['', ''], await labels(editor, second))
    good(await editor.act('undo', { of: [idIn(undo, 'change')], changeId: next() }))
    record('redo', after, await labels(editor, second))
    const race = await Promise.all(
      [third, fourth].map(async (file) =>
        editor.act('edit', { ...(await based(editor, file)), edits: [{ ...command, start: 103 }] }),
      ),
    )
    record(
      'one reservation',
      ['changed_since', 'saved'],
      race.map((result) => (isRefusal(result) ? result.refused : 'saved')).sort(),
    )
    const two = await Promise.all([third, fourth].map((file) => labels(editor, file)))
    record(
      'one consecutive range',
      ['DOC-0103', 'DOC-0104'],
      two.flat().filter((label) => label !== ''),
    )
    const bytes = await download(editor, 'pdf')
    const reopened = good(openPdf(bytes))
    record(
      'saved pages',
      before,
      good(reopened.pageIndex()).map((page) => page.bates),
    )
    record('saved media', 2, reopened.images().length)
    record('unchanged original', true, (await download(editor, 'original')).equals(placedPdf()))
    const live = await restart()
    record('restart first', before, await labels(live))
    record('restart second', after, await labels(live, second))
  })
}
it('L09 numbers two PDF files and rejects overlapping reservations with the installed client [cap:PD-28] [cap:CMD-PDF-BATES]', async () => {
  expect((await compare().sdk()).at(-1)).toEqual(['DOC-0101', 'DOC-0102'])
}, 180000)
it('L09 compares permanent PDF labels and races over HTTP and MCP [cap:PD-28] [cap:CMD-PDF-BATES]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 240000)
