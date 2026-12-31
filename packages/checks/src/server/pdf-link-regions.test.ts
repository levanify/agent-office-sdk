import { isRefusal, type OfficeActionClient } from '@office/core'
import { openPdf } from '@office/pdf'
import { it, expect } from 'vitest'
import { Schema } from 'effect'
import { linkedPdf } from './linked-pdf.cases.ts'
import { pdfEdits } from './pdf-edits.ts'
import { good, idIn } from './test-office.ts'

const region = { left: 20, bottom: 30, right: 50, top: 60 }
const example = {
  edit: 'setPdfLink',
  revision: 0,
  page: 1,
  region,
  destination: { kind: 'named', name: 'Introduction', page: 1 },
}
const web = { kind: 'web', url: 'https://example.org/a(b)?quarter=1' }
const link = Schema.Struct({
  link: Schema.Struct({
    name: Schema.optional(Schema.String),
    target: Schema.optional(Schema.Int),
    url: Schema.optional(Schema.String),
    region: Schema.Struct({ left: Schema.Finite, bottom: Schema.Finite, right: Schema.Finite, top: Schema.Finite }),
  }),
})
function compare() {
  return pdfEdits(linkedPdf(), async ({ id, editor, peer, viewer, outsider, next, record, download, restart }) => {
    const capabilities = { id, what: 'capabilities', place: 'pdf.setPdfLink' } as const
    const discovery = await editor.act('fetch', capabilities)
    expect(isRefusal(discovery)).toBe(false)
    const op = good(discovery).operations?.[0]
    record('region discovery', [example, 'allowed', 'editor', 1], [op?.example, op?.permission, op?.role, op?.version])
    record('viewer permission', 'denied', good(await viewer.act('fetch', capabilities)).operations?.[0]?.permission)
    const ask = { id, what: 'object', place: 'pdf.links 2' } as const
    const read = async (who: OfficeActionClient) => good(await who.act('fetch', ask))
    const based = (reply: Awaited<ReturnType<typeof read>>) => ({
      id,
      baseRevision: reply.revision,
      request: reply.request,
      seen: [reply.seen],
      changeId: next(),
    })
    const shown = (reply: Awaited<ReturnType<typeof read>>) =>
      reply.objects?.map((item) => [item.id, Schema.decodeUnknownSync(link)(item.pdf).link])
    const denied = (name: string, expected: string, value: unknown) =>
      record(name, expected, isRefusal(value) ? value.refused : 'accepted')
    const first = { ...example, page: 2 }
    denied('other tenant', 'not_found', await outsider.act('fetch', ask))
    denied('viewer', 'not_allowed', await viewer.act('edit', { ...based(await read(viewer)), edits: [first] }))
    const stale = await read(peer)
    for (const [name, why, bad] of [
      ['missing link', 'deleted', { id: 'l_90g0R' }],
      ['mismatch', 'changed_since', { revision: 1 }],
      ['invalid region', 'invalid', { region: { ...region, right: 500 } }],
      ['credentials', 'invalid', { destination: { kind: 'web', url: 'https://private@example.org' } }],
      ['executable', 'invalid', { destination: { kind: 'web', url: 'javascript:void(0)' } }],
      ['missing name', 'invalid', { destination: { kind: 'named', name: 'Missing' } }],
    ] as const) {
      denied(
        name,
        why,
        await editor.act('edit', { ...based(await read(editor)), edits: [first, { ...first, ...bad }] }),
      )
    }
    const before = await read(editor)
    record('no partial creation', [0, []], [before.revision, shown(before)])
    const request = good(editor.prepare('edit', { ...based(before), edits: [first] }))
    const result = good(await request.send()),
      retry = good(await request.send()),
      change = idIn(result, 'change')
    record('retry', [1, 1, true], [result.revision, retry.revision, change === retry.change])
    const named = [['l_11g0R', { name: 'Introduction', target: 1, region }]]
    record('named region', named, shown(await read(viewer)))
    const names = good(await viewer.act('fetch', { ...ask, place: 'pdf.destinations' }))
    record(
      'named page',
      [['3 0 R', 'Introduction', 1]],
      names.objects?.map((item) => [item.id, item.text, item.pdf?.page]),
    )
    denied('stale creation', 'changed_since', await peer.act('edit', { ...based(stale), edits: [first] }))
    const saved = await download(editor, 'pdf')
    record('saved name', true, saved.includes('/Introduction [3 0 R /Fit]'))
    record('original unchanged', true, (await download(editor, 'original')).equals(linkedPdf()))
    const edit = good(
      await editor.act('edit', {
        ...based(await read(editor)),
        edits: [{ ...first, id: 'l_11g0R', revision: 1, destination: web }],
      }),
    )
    const active = [['l_11g0R', { url: web.url, region }]]
    record('web region', active, shown(await read(viewer)))
    const bytes = await download(editor, 'pdf')
    record('URI action', true, bytes.includes('/S /URI'))
    record(
      'hidden annotation preserved',
      true,
      good(openPdf(bytes))
        .links()
        .some((item) => String(item.id) === 'l_9g0R'),
    )
    const back = await restart()
    record('restart', active, shown(await read(back)))
    const undone = good(await back.act('undo', { of: [idIn(edit, 'change')], changeId: next() }))
    record('undo', named, shown(await read(back)))
    const redone = good(await back.act('undo', { of: [idIn(undone, 'change')], changeId: next() }))
    record('redo', active, shown(await read(back)))
    good(await back.act('undo', { of: [idIn(redone, 'change')], changeId: next() }))
    good(await back.act('undo', { of: [change], changeId: next() }))
    record('creation undone', [], shown(await read(back)))
  })
}
it('L09 creates and inspects named and web PDF regions through the installed client [cap:PD-06] [cap:CMD-PDF-SET-PDF-LINK]', async () => {
  expect((await compare().sdk()).at(-1)).toEqual([])
}, 120000)
it('L09 compares PDF region edits, web refusals, retry, persistence and undo over HTTP and MCP [cap:PD-06] [cap:CMD-PDF-SET-PDF-LINK]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 120000)
