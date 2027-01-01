import { isRefusal, type OfficeActionClient } from '@office/core'
import { openPdf } from '@office/pdf'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { pdfEdits } from './pdf-edits.ts'
import { importedPdf } from './imported-pdf.cases.ts'
import { good, idIn } from './test-office.ts'

const runId = 'r_6g0R'
const direct = { edit: 'editText', revision: 0, runId, start: 0, end: 2, replacement: 'XY' }
const options = { query: 'AB', replacement: 'CD', policy: 'next', from: { runId, offset: 2 } } as const
const all = { query: 'AB', replacement: 'EF', policy: 'all' } as const
const run = Schema.Struct({ text: Schema.String, font: Schema.String, size: Schema.Finite })
const hit = Schema.Struct({
  runId: Schema.String,
  page: Schema.Finite,
  start: Schema.Finite,
  end: Schema.Finite,
  text: Schema.String,
  font: Schema.String,
  size: Schema.Finite,
  advance: Schema.Finite,
  quads: Schema.Array(Schema.Array(Schema.Finite)),
})
const entry = Schema.Struct({ run: Schema.optional(run), hit: Schema.optional(hit) })
const preview = (input: object) => 'pdf.replace ' + JSON.stringify(input)
function compare() {
  return pdfEdits(importedPdf(), async ({ id, editor, peer, viewer, outsider, next, record, download, restart }) => {
    for (const name of ['editText', 'replaceText']) {
      const ask = { id, what: 'capabilities', place: 'pdf.' + name } as const
      const reply = await editor.act('fetch', ask)
      expect(isRefusal(reply)).toBe(false)
      const op = good(reply).operations?.[0]
      record(
        'import discovery ' + name,
        ['editor', 1, 'allowed', 'denied'],
        [op?.role, op?.version, op?.permission, good(await viewer.act('fetch', ask)).operations?.[0]?.permission],
      )
    }
    const page = (n: number) => 'pdf.runs ' + n
    const read = async (who: OfficeActionClient, place = page(1)) =>
      good(await who.act('fetch', { id, what: 'object', place }))
    const current = await read(editor)
    const base = (reply: typeof current) => ({
      id,
      baseRevision: reply.revision,
      seen: [reply.seen],
      request: reply.request,
      changeId: next(),
    })
    const text = (reply: typeof current) => Schema.decodeUnknownSync(entry)(reply.objects?.[0]?.pdf).run?.text
    const hits = (reply: typeof current) =>
      reply.objects?.map((item) => Schema.decodeUnknownSync(hit)(Schema.decodeUnknownSync(entry)(item.pdf).hit)) ?? []
    const denied = (op: string, reason: string, result: unknown) =>
      record(op, reason, isRefusal(result) ? result.refused : 'accepted')
    const outline = good(await viewer.act('fetch', { id, what: 'outline' }))
    record(
      'discovery instructions',
      true,
      outline.notes?.some((line) =>
        ['pdf.runs 1', 'pdf.replace', 'editText', 'replaceText'].every((word) => line.includes(word)),
      ),
    )
    record(
      'source segments',
      [runId, { text: 'AB AB ab', font: 'Courier', size: 10 }],
      [current.objects?.[0]?.id, Schema.decodeUnknownSync(entry)(current.objects?.[0]?.pdf).run],
    )
    record('clipped run hidden', [], (await read(viewer, page(3))).objects ?? [])
    denied('tenant', 'not_found', await outsider.act('fetch', { id, what: 'object', place: page(1) }))
    denied('tenant preview', 'not_found', await outsider.act('fetch', { id, what: 'object', place: preview(all) }))
    for (const [label, reason, place] of [
      ['clipped preview', 'invalid', preview({ ...all, query: 'SECRET', replacement: 'HIDDEN' })],
      ['unknown field', 'invalid', preview({ ...all, skip: true })],
      ['malformed', 'invalid', 'pdf.replace {'],
      ['wrong page', 'invalid', page(4)],
      ['longer', 'unsupported', preview({ ...all, replacement: 'XYZ' })],
      ['bad start', 'invalid', preview({ ...all, from: options.from })],
    ] as const)
      denied(label, reason, await editor.act('fetch', { id, what: 'object', place }))
    denied('viewer direct', 'not_allowed', await viewer.act('edit', { ...base(await read(viewer)), edits: [direct] }))
    for (const [label, reason, change] of [
      ['incompatible length', 'unsupported', { ...direct, replacement: 'Z' }],
      ['hidden stream', 'deleted', { ...direct, runId: 'r_8g0R' }],
      ['bad revision', 'changed_since', { ...direct, revision: 1 }],
      ['wrong encoding', 'invalid', { ...direct, replacement: '日本' }],
      ['invalid range', 'invalid', { ...direct, start: 2 }],
    ] as const)
      denied(label, reason, await editor.act('edit', { ...base(await read(editor)), edits: [change] }))
    const stale = await read(peer)
    const request = good(editor.prepare('edit', { ...base(await read(editor)), edits: [direct] }))
    const first = good(await request.send())
    record(
      'direct retry',
      [1, true, 'XY AB ab'],
      [first.revision, good(await request.send()).change === first.change, text(await read(viewer))],
    )
    denied('peer stale', 'changed_since', await peer.act('edit', { ...base(stale), edits: [direct] }))
    const saved = await download(editor, 'pdf')
    record(
      'original stream rewritten',
      [true, false, true],
      [saved.includes('(X) Tj (Y AB ab) Tj'), saved.includes('(A) Tj (B AB ab) Tj'), saved.includes('(SECRET) Tj')],
    )
    const who = await restart()
    const single = await read(who, preview(options))
    const selected = hits(single)
    record(
      'selected geometry',
      [
        {
          runId,
          page: 1,
          start: 3,
          end: 5,
          text: 'AB',
          font: 'Courier',
          size: 10,
          advance: 12,
          quads: [
            [38, 52, 44, 52, 44, 62, 38, 62],
            [44, 52, 50, 52, 50, 62, 44, 62],
          ],
        },
      ],
      selected,
    )
    const replace = { edit: 'replaceText', revision: 1, scope: 'imported', ...options, hits: selected }
    denied('viewer replace', 'not_allowed', await viewer.act('edit', { ...base(await read(viewer)), edits: [replace] }))
    const reviewed = await read(who, preview(all))
    const complete = { edit: 'replaceText', revision: 1, scope: 'imported', ...all, hits: hits(reviewed) }
    record(
      'review all before',
      [3, 6, 0],
      complete.hits.map((item) => item.start),
    )
    for (const [label, bad] of [
      ['altered geometry', { ...complete, hits: complete.hits.map((item) => ({ ...item, advance: 13 })) }],
      ['missing hit', { ...complete, hits: complete.hits.slice(1) }],
      ['wrong plan revision', { ...complete, revision: 0 }],
    ] as const)
      denied(label, 'changed_since', await who.act('edit', { ...base(await read(who)), edits: [bad] }))
    denied(
      'atomic rollback',
      'changed_since',
      await who.act('edit', { ...base(await read(who)), edits: [replace, complete] }),
    )
    record('unchanged after rollback', 'XY AB ab', text(await read(who)))
    const second = good(await who.act('edit', { ...base(await read(who, preview(options))), edits: [replace] }))
    record('replace next', 'XY CD ab', text(await read(viewer)))
    const final = await read(who, preview(all))
    const replaceAll = { ...complete, revision: 2, hits: hits(final) }
    record(
      'all remaining',
      [
        [1, 6, 'ab'],
        [2, 0, 'AB'],
      ],
      replaceAll.hits.map((item) => [item.page, item.start, item.text]),
    )
    const prepared = good(who.prepare('edit', { ...base(final), edits: [replaceAll] }))
    const result = good(await prepared.send())
    record('all retry', [3, true], [result.revision, good(await prepared.send()).change === result.change])
    const values = async () => [text(await read(viewer)), text(await read(viewer, page(2)))]
    record('final text', ['XY CD EF', 'EF BA'], await values())
    const edited = await download(who, 'pdf')
    record('reopened search', [], good(openPdf(edited)).search({ query: 'AB' }))
    record('original unchanged', true, (await download(who, 'original')).equals(importedPdf()))
    const undo = async (event: typeof result) =>
      good(await who.act('undo', { of: [idIn(event, 'change')], changeId: next() }))
    const undone = await undo(result)
    record('undo all', ['XY CD ab', 'AB BA'], await values())
    const redone = await undo(undone)
    record('redo all', ['XY CD EF', 'EF BA'], await values())
    await undo(redone)
    await undo(second)
    await undo(first)
    record('undo original', ['AB AB ab', 'AB BA'], await values())
  })
}
it('L09 edits adjacent imported strings and reviews next and all through the installed PDF client [cap:PD-11] [cap:PD-12] [cap:PD-12-EXT] [cap:CMD-PDF-EDIT-TEXT] [cap:CMD-PDF-REPLACE-TEXT]', async () => {
  expect((await compare().sdk()).at(-1)).toEqual(['AB AB ab', 'AB BA'])
}, 120000)
it('L09 compares imported PDF changes, crop boundaries, preview integrity, persistence and undo via HTTP and MCP [cap:PD-11] [cap:PD-12] [cap:PD-12-EXT] [cap:CMD-PDF-EDIT-TEXT] [cap:CMD-PDF-REPLACE-TEXT]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 120000)
