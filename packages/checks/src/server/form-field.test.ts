import { isRefusal, type OfficeActionClient } from '@office/core'
import { openPdf } from '@office/pdf'
import { expect, it } from 'vitest'
import { pdfEdits } from './pdf-edits.ts'
import { placedPdf } from './placed-pdf.cases.ts'
import { good, idIn } from './test-office.ts'

function compare() {
  const bytes = placedPdf()
  return pdfEdits(bytes, async ({ id, editor, viewer, outsider, peer, next, restart, download, record }) => {
    const ask = { id, what: 'object', place: 'pdf.fields' } as const
    const read = async (who: OfficeActionClient) => good(await who.act('fetch', ask))
    const fields = async (who: OfficeActionClient) =>
      (await read(who)).objects?.flatMap((item) => item.pdf?.field ?? []) ?? []
    const names = async (who: OfficeActionClient) => (await fields(who)).map((field) => field.name)
    const based = async (who: OfficeActionClient) => {
      const info = await read(who)
      return {
        id,
        baseRevision: info.revision,
        exactRevision: true,
        request: info.request,
        seen: [info.seen],
        changeId: next(),
      }
    }
    const target = { id, what: 'capabilities', place: 'pdf.formField' } as const
    const op = good(await editor.act('fetch', target)).operations?.[0]
    record('discovery', ['pdf.formField', 'editor', 'allowed'], [op?.id, op?.role, op?.permission])
    const denied = (name: string, expected: string, result: unknown) =>
      record(name, expected, isRefusal(result) ? result.refused : 'accepted')
    const first = { pageId: '3 0 R', left: 20, bottom: 94, right: 170, top: 114 }
    const second = { pageId: '4 0 R', left: 20, bottom: 8, right: 170, top: 28 }
    const command = { edit: 'formField', kind: 'text', name: 'Name', widgets: [first, second] }
    record('empty', [], await names(viewer))
    denied('viewer', 'not_allowed', await viewer.act('edit', { ...(await based(viewer)), edits: [command] }))
    denied('tenant', 'not_found', await outsider.act('fetch', ask))
    denied(
      'missing',
      'deleted',
      await editor.act('edit', {
        ...(await based(editor)),
        edits: [{ ...command, widgets: [{ ...first, pageId: '221 0 R' }] }],
      }),
    )
    denied(
      'out of crop',
      'invalid',
      await editor.act('edit', { ...(await based(editor)), edits: [{ ...command, widgets: [{ ...first, left: 0 }] }] }),
    )
    denied(
      'atomic duplication',
      'invalid',
      await editor.act('edit', { ...(await based(editor)), edits: [command, command] }),
    )
    record('rollback', [], await names(viewer))
    const stale = await based(peer)
    const ready = good(editor.prepare('edit', { ...(await based(editor)), edits: [command] }))
    const submitted = good(await ready.send())
    record('retry', true, idIn(submitted, 'change') === idIn(good(await ready.send()), 'change'))
    denied('stale', 'changed_since', await peer.act('edit', { ...stale, edits: [command] }))
    const text = (await fields(editor))[0]
    if (!text) throw Error('Expected the created field')
    record(
      'repeated',
      [1, 2],
      text.widgets.map((widget) => widget.page),
    )
    const anchor = { ...first, right: 40, bottom: 24, top: 44 }
    const check = { ...command, kind: 'checkbox', name: 'Consent', before: text.fieldId, widgets: [anchor] }
    const inserted = good(await editor.act('edit', { ...(await based(editor)), edits: [check] }))
    const ordered = ['Consent', 'Name']
    record('field order', ordered, await names(viewer))
    record(
      'widget order',
      [[1], [2, 1]],
      (await fields(viewer)).map((f) => f.widgets.map((w) => w.tab)),
    )
    denied(
      'overlap',
      'invalid',
      await editor.act('edit', { ...(await based(editor)), edits: [{ ...check, name: 'Check' }] }),
    )
    const undo = good(await editor.act('undo', { of: [idIn(inserted, 'change')], changeId: next() }))
    record('undo', ['Name'], await names(viewer))
    good(await editor.act('undo', { of: [idIn(undo, 'change')], changeId: next() }))
    record('redo', ordered, await names(viewer))
    good(
      await editor.act('edit', {
        ...(await based(editor)),
        edits: [{ edit: 'fill', fieldId: text.fieldId, value: 'Taylor' }],
      }),
    )
    const file = good(openPdf(await download(editor, 'pdf')))
    record(
      'reopened',
      [false, 'Taylor'],
      file.fields().map((f) => f.value),
    )
    record('preserved image', 2, file.images().length)
    record('original preserved', true, (await download(editor, 'original')).equals(bytes))
    record('restart', ordered, await names(await restart()))
  })
}
it('L09 creates PDF widgets with explicit order and repeated controls through the installed client [cap:PD-37] [cap:CMD-PDF-FORM-FIELD]', async () => {
  expect((await compare().sdk()).at(-1)).toEqual(['Consent', 'Name'])
}, 180000)
it('L09 compares PDF field authoring, tab order and recovery over HTTP and MCP [cap:PD-37] [cap:CMD-PDF-FORM-FIELD]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 240000)
