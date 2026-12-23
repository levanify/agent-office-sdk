import { isRefusal, type OfficeActionClient } from '@office/core'
import { openPdf } from '@office/pdf'
import { expect, it } from 'vitest'
import { pdfEdits } from './pdf-edits.ts'
import { placedPdf } from './placed-pdf.cases.ts'
import { good, idIn } from './test-office.ts'

const rotate = { edit: 'rotatePages', ids: ['3 0 R'], angle: 0 }
const move = { edit: 'movePages', ids: ['3 0 R'], before: null }
const remove = { edit: 'deletePages', ids: ['4 0 R'], destinationPolicy: 'reject' }
const original = [
  ['3 0 R', 90, 100, 200],
  ['4 0 R', 0, 200, 100],
]
const turned = [
  ['3 0 R', 0, 200, 100],
  ['4 0 R', 0, 200, 100],
]
const moved = [turned[1], turned[0]]
const kept = [turned[0]]
function compare() {
  return pdfEdits(placedPdf(), async ({ id, editor, viewer, peer, outsider, restart, record, next, download }) => {
    const ask = { id, what: 'object', place: 'pdf.pages' } as const
    const read = async (who: OfficeActionClient) => good(await who.act('fetch', ask))
    const rows = async (who: OfficeActionClient) =>
      (await read(who)).objects?.map((o) => [o.id, o.pdf?.arrangement?.angle, o.pdf?.width, o.pdf?.height])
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
    for (const cmd of [rotate, move, remove]) {
      const caps = { id, what: 'capabilities', place: 'pdf.' + cmd.edit } as const
      const op = good(await editor.act('fetch', caps)).operations?.[0]
      record(
        cmd.edit + ' discovery',
        ['pdf.' + cmd.edit, 'allowed', 'editor', 1],
        [op?.id, op?.permission, op?.role, op?.version],
      )
      record(
        cmd.edit + ' viewer discovery',
        'denied',
        good(await viewer.act('fetch', caps)).operations?.[0]?.permission,
      )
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
    }
    denied(
      'all pages',
      'invalid',
      await editor.act('edit', { ...(await based(editor)), edits: [{ ...remove, ids: ['3 0 R', '4 0 R'] }] }),
    )
    denied(
      'invalid anchor',
      'invalid',
      await editor.act('edit', { ...(await based(editor)), edits: [{ ...move, before: '3 0 R' }] }),
    )
    denied(
      'atomic',
      'invalid',
      await editor.act('edit', { ...(await based(editor)), edits: [rotate, { ...move, before: '3 0 R' }] }),
    )
    record('refusal retained pages', original, await rows(editor))
    for (const [cmd, before, expected] of [
      [rotate, original, turned],
      [move, turned, moved],
      [remove, moved, kept],
    ] as const) {
      const stale = await based(peer),
        input = await based(editor)
      const request = good(editor.prepare('edit', { ...input, edits: [cmd] }))
      const updated = good(await request.send())
      const change = idIn(updated, 'change')
      record(cmd.edit + ' summary', true, (updated.changes?.length ?? 0) > 0)
      const diff = good(await editor.act('fetch', { id, what: 'comparison', since: input.baseRevision }))
      record(cmd.edit + ' comparison', true, diff.differences?.some((item) => item.category === cmd.edit) === true)
      const retry = good(await request.send())
      record(cmd.edit + ' retry', true, retry.change === updated.change && retry.revision === updated.revision)
      denied(cmd.edit + ' concurrency', 'changed_since', await peer.act('edit', { ...stale, edits: [rotate] }))
      record(cmd.edit + ' visible', expected, await rows(viewer))
      const bytes = await download(editor, 'pdf')
      const copy = good(openPdf(bytes))
      record(
        cmd.edit + ' reopen',
        expected,
        good(copy.pageIndex()).map(({ id, page, angle }) => {
          const view = good(copy.navigate({ page, zoom: 1 }))
          return [id, angle, view.frame.width, view.frame.height]
        }),
      )
      const undo = good(await editor.act('undo', { of: [change], changeId: next() }))
      record(cmd.edit + ' undo', before, await rows(editor))
      good(await editor.act('undo', { of: [idIn(undo, 'change')], changeId: next() }))
      record(cmd.edit + ' redo', expected, await rows(editor))
    }
    denied('stale cursor', 'changed_since', await viewer.act('fetch', { ...ask, limit: 1, after }))
    const latest = await download(editor, 'pdf')
    record('removed placement', false, latest.includes('/i_B'))
    record('original preserved', true, (await download(editor, 'original')).equals(placedPdf()))
    const resumed = await restart()
    record('restart', kept, await rows(resumed))
  })
}
it('L09 uses the installed SDK to index, turn, move and remove PDF pages across restart [cap:PD-20] [cap:PD-21] [cap:PD-22] [cap:CMD-PDF-DELETE-PAGES] [cap:CMD-PDF-MOVE-PAGES] [cap:CMD-PDF-ROTATE-PAGES]', async () => {
  expect((await compare().sdk()).at(-1)).toEqual(kept)
}, 180_000)
it('L09 compares PDF page edits, roles, recovery and reopening on HTTP and MCP [cap:PD-20] [cap:PD-21] [cap:PD-22] [cap:CMD-PDF-DELETE-PAGES] [cap:CMD-PDF-MOVE-PAGES] [cap:CMD-PDF-ROTATE-PAGES]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 240_000)
