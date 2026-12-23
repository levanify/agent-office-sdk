import { isRefusal, type OfficeActionClient } from '@office/core'
import { openPdf } from '@office/pdf'
import { expect, it } from 'vitest'
import { pdfEdits } from './pdf-edits.ts'
import { placedPdf } from './placed-pdf.cases.ts'
import { good, idIn } from './test-office.ts'

const command = { edit: 'pageBoxes', ids: ['3 0 R'], media: [0, 0, 200, 120], crop: [20, 20, 180, 110], scale: 1 }
const original = [[0, 0, 220, 140], [10, 20, 210, 120], 1, 90, 100, 200]
const updated = [command.media, command.crop, 1, 90, 90, 160]
function compare() {
  return pdfEdits(placedPdf(), async ({ id, editor, viewer, peer, outsider, restart, record, next, download }) => {
    const ask = { id, what: 'object', place: 'pdf.pages' } as const
    const read = async (who: OfficeActionClient) => good(await who.act('fetch', ask))
    const rows = async (who: OfficeActionClient) => {
      const p = (await read(who)).objects?.[0]?.pdf
      const a = p?.arrangement
      return [a?.media, a?.crop, a?.unit, a?.angle, p?.width, p?.height]
    }
    const based = async (who: OfficeActionClient) => {
      const view = await read(who)
      return {
        id,
        baseRevision: view.revision,
        exactRevision: true,
        changeId: next(),
        request: view.request,
        seen: [view.seen],
      }
    }
    const denied = (name: string, expected: string, result: unknown) =>
      record(name, expected, isRefusal(result) ? result.refused : 'accepted')
    record('index', original, await rows(viewer))
    const first = good(await viewer.act('fetch', { ...ask, limit: 1 }))
    const after = idIn(first, 'next')
    record('continued page', '4 0 R', good(await viewer.act('fetch', { ...ask, limit: 1, after })).objects?.[0]?.id)
    denied('tenant', 'not_found', await outsider.act('fetch', ask))
    const cmd = command
    const caps = { id, what: 'capabilities', place: 'pdf.' + cmd.edit } as const
    const op = good(await editor.act('fetch', caps)).operations?.[0]
    record(
      cmd.edit + ' discovery',
      ['pdf.' + cmd.edit, 'allowed', 'editor', 1],
      [op?.id, op?.permission, op?.role, op?.version],
    )
    record(cmd.edit + ' viewer discovery', 'denied', good(await viewer.act('fetch', caps)).operations?.[0]?.permission)
    denied(cmd.edit + ' viewer', 'not_allowed', await viewer.act('edit', { ...(await based(viewer)), edits: [cmd] }))
    denied(
      cmd.edit + ' missing',
      'deleted',
      await editor.act('edit', { ...(await based(editor)), edits: [{ ...cmd, ids: ['77 0 R'] }] }),
    )
    denied(
      cmd.edit + ' duplicate',
      'invalid',
      await editor.act('edit', { ...(await based(editor)), edits: [{ ...cmd, ids: ['3 0 R', '3 0 R'] }] }),
    )
    denied(
      'outside media',
      'invalid',
      await editor.act('edit', { ...(await based(editor)), edits: [{ ...cmd, crop: [0, 0, 220, 140] }] }),
    )
    denied(
      'clipped image',
      'unsupported',
      await editor.act('edit', { ...(await based(editor)), edits: [{ ...cmd, crop: [90, 30, 160, 80] }] }),
    )
    denied(
      'mixed rejection',
      'invalid',
      await editor.act('edit', { ...(await based(editor)), edits: [cmd, { ...cmd, crop: [50, 50, 10, 60] }] }),
    )
    record('retained', original, await rows(editor))
    const stale = await based(peer)
    const input = await based(editor)
    const prepared = good(editor.prepare('edit', { ...input, edits: [cmd] }))
    const result = good(await prepared.send())
    const change = idIn(result, 'change')
    const retry = good(await prepared.send())
    record('retry', true, retry.change === change && retry.revision === result.revision)
    record('summary', true, (result.changes?.length ?? 0) > 0)
    const diff = good(await editor.act('fetch', { id, what: 'comparison', since: input.baseRevision }))
    record('comparison', true, diff.differences?.some((item) => item.category === cmd.edit) === true)
    denied('stale selection', 'changed_since', await peer.act('edit', { ...stale, edits: [cmd] }))
    denied('stale cursor', 'changed_since', await viewer.act('fetch', { ...ask, limit: 1, after }))
    record('shared geometry', updated, await rows(viewer))
    const bytes = await download(editor, 'pdf')
    const copy = good(openPdf(bytes))
    const firstPage = good(copy.pageIndex({ media: true }))[0]
    record('reopen boxes', [command.media, command.crop], [firstPage?.media, firstPage?.crop])
    record('reopen image', { x: 30, y: 20, width: 60, height: 20 }, copy.images()[0]?.box)
    const undo = good(await editor.act('undo', { of: [change], changeId: next() }))
    record('undo', original, await rows(viewer))
    good(await editor.act('undo', { of: [idIn(undo, 'change')], changeId: next() }))
    record('redo', updated, await rows(viewer))
    record('source unchanged', true, (await download(editor, 'original')).equals(placedPdf()))
    record('restart', updated, await rows(await restart()))
  })
}
it('L09 verifies PDF page box revisions and downloaded geometry using the installed SDK [cap:PD-25] [cap:CMD-PDF-PAGE-BOXES]', async () => {
  expect((await compare().sdk()).at(-1)).toEqual(updated)
}, 180_000)
it('L09 compares PDF page box permissions, image geometry and undo over HTTP and MCP [cap:PD-25] [cap:CMD-PDF-PAGE-BOXES]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 240_000)
