import { readFile } from 'node:fs/promises'
import { loadFonts } from '@office/draw'
import { isRefusal, type OfficeActionClient } from '@office/core'
import { openPdf } from '@office/pdf'
import { expect, it } from 'vitest'
import { pdfEdits } from './pdf-edits.ts'
import { placedPdf } from './placed-pdf.cases.ts'
import { good, idIn } from './test-office.ts'

const fonts = await loadFonts(
  (name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)),
  ['Liberation Mono'],
)
const face = fonts.face({ family: 'Liberation Mono', bold: false, italic: false })
const back = { edit: 'watermark', layer: 'background', asset: { text: 'DRAFT' }, opacity: 0.2, pages: 'all' }
const front = { ...back, layer: 'foreground', asset: { image: 'i_A' }, pages: ['4 0 R'], opacity: 0.65 }
const running = {
  edit: 'pageFurniture',
  pages: 'all',
  header: 'Audit',
  footer: '{page}',
  number: { start: 1, padding: 1 },
}
function compare() {
  return pdfEdits(placedPdf(), async ({ id, editor, viewer, outsider, peer, next, restart, download, record }) => {
    const ask = { id, what: 'object', place: 'pdf.pages' } as const
    const read = async (who: OfficeActionClient) => good(await who.act('fetch', ask))
    const labels = async (who: OfficeActionClient) =>
      (await read(who)).objects?.map(
        (item) => item.pdf?.arrangement?.watermarks?.map((mark) => mark.layer).join(',') ?? '',
      )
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
    const target = { id, what: 'capabilities', place: 'pdf.watermark' } as const
    const operation = good(await editor.act('fetch', target)).operations?.[0]
    record('discovery', ['pdf.watermark', 'editor', 'allowed'], [operation?.id, operation?.role, operation?.permission])
    record('viewer operation', 'denied', good(await viewer.act('fetch', target)).operations?.[0]?.permission)
    denied('viewer', 'not_allowed', await viewer.act('edit', { ...(await based(viewer)), edits: [back] }))
    denied('tenant', 'not_found', await outsider.act('fetch', ask))
    denied(
      'absent page',
      'deleted',
      await editor.act('edit', { ...(await based(editor)), edits: [{ ...back, pages: ['998 0 R'] }] }),
    )
    denied(
      'bad opacity',
      'invalid',
      await editor.act('edit', { ...(await based(editor)), edits: [{ ...back, opacity: 1.5 }] }),
    )
    denied(
      'mixed refusal',
      'invalid',
      await editor.act('edit', {
        ...(await based(editor)),
        edits: [running, { ...back, pages: ['3 0 R', '3 0 R'] }],
      }),
    )
    record(
      'no partial header',
      true,
      (await read(viewer)).objects?.every((item) => item.pdf?.arrangement?.running === undefined),
    )
    denied(
      'missing picture',
      'deleted',
      await editor.act('edit', { ...(await based(editor)), edits: [{ ...front, asset: { image: 'i_missing' } }] }),
    )
    const stale = await based(peer)
    const start = await based(editor)
    const request = good(editor.prepare('edit', { ...start, edits: [back] }))
    const first = good(await request.send())
    record('retry', true, first.change !== undefined && first.change === good(await request.send()).change)
    record('summary', true, (first.changes?.length ?? 0) > 0)
    const before = ['background', 'background']
    const after = ['background', 'background,foreground']
    record('two pages', before, await labels(viewer))
    denied('stale mark', 'changed_since', await peer.act('edit', { ...stale, edits: [back] }))
    const delta = good(await editor.act('fetch', { id, what: 'comparison', since: start.baseRevision }))
    record('comparison', true, delta.differences?.some((d) => d.category === 'watermark') === true)
    const add = good(await editor.act('edit', { ...(await based(editor)), edits: [running, front] }))
    record('two layers', after, await labels(viewer))
    const bytes = await download(editor, 'pdf')
    const doc = good(openPdf(bytes))
    record('saved count', 2, doc.count)
    record(
      'saved placement pages',
      [1, 2],
      doc.images().map((p) => p.page),
    )
    record(
      'saved marks',
      true,
      bytes.includes('(DRAFT) Tj') && bytes.includes('(Audit) Tj') && bytes.includes('/ca 0.65'),
    )
    const undo = good(await editor.act('undo', { of: [idIn(add, 'change')], changeId: next() }))
    record('undo picture', before, await labels(viewer))
    good(await editor.act('undo', { of: [idIn(undo, 'change')], changeId: next() }))
    record('redo picture', after, await labels(viewer))
    const remove = good(await editor.act('edit', { ...(await based(editor)), edits: [{ ...back, asset: null }] }))
    record('remove background', ['', 'foreground'], await labels(viewer))
    const result = good(openPdf(await download(editor, 'pdf'), face))
    record(
      'independent running content',
      ['1', '2'],
      good(result.pageIndex()).map((page) => page.running?.footer),
    )
    record(
      'independent image',
      true,
      JSON.stringify(good(result.render({ page: 2 })).drawing.instructions).includes('0.65'),
    )
    good(await editor.act('undo', { of: [idIn(remove, 'change')], changeId: next() }))
    record('undo removal', after, await labels(viewer))
    record('untouched source', true, (await download(editor, 'original')).equals(placedPdf()))
    record('restart', after, await labels(await restart()))
  })
}
it('L09 preserves PDF picture marks after removing the background through the installed client [cap:PD-27] [cap:CMD-PDF-WATERMARK]', async () => {
  expect((await compare().sdk()).at(-1)).toEqual(['background', 'background,foreground'])
}, 180_000)
it('L09 compares PDF mark layers, roles, retry and undo on HTTP and MCP [cap:PD-27] [cap:CMD-PDF-WATERMARK]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 240_000)
