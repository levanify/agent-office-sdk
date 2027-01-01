import { isRefusal, type OfficeActionClient } from '@office/core'
import { openPdf } from '@office/pdf'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { pdfEdits } from './pdf-edits.ts'
import { selectablePdf } from './selectable-pdf.cases.ts'
import { good, idIn } from './test-office.ts'

const shape = Schema.Struct({
  markup: Schema.Struct({
    kind: Schema.String,
    color: Schema.String,
    thickness: Schema.optional(Schema.Finite),
    quads: Schema.Array(Schema.Array(Schema.Finite)),
  }),
})
const quads = [
  [56, 40, 56, 52, 36, 52, 36, 40],
  [56, 52, 56, 64, 36, 64, 36, 52],
]
const mark = { edit: 'highlight', color: '#FFFF00' }
const under = { edit: 'underline', style: { color: '#125E21', thickness: 1 } }
const strike = { edit: 'strike', style: { color: '#A9130D', thickness: 1.5 } }
const all = [mark, under, strike]
function compare() {
  return pdfEdits(selectablePdf(), async ({ id, editor, viewer, peer, outsider, next, restart, record, download }) => {
    for (const { edit } of all) {
      const ask = { id, what: 'capabilities', place: 'pdf.' + edit } as const
      const response = await editor.act('fetch', ask)
      expect(isRefusal(response)).toBe(false)
      const operation = good(response).operations?.[0]
      record(
        'markup discovery ' + edit,
        ['editor', 1, 'allowed', 'denied'],
        [
          operation?.role,
          operation?.version,
          operation?.permission,
          good(await viewer.act('fetch', ask)).operations?.[0]?.permission,
        ],
      )
    }
    const query = { id, what: 'object', place: 'pdf.markup 1' } as const
    const read = async (who: OfficeActionClient) => good(await who.act('fetch', query))
    const before = await read(editor)
    const inspect = (view: typeof before) =>
      view.objects?.map((item) => Schema.decodeUnknownSync(shape)(item.pdf).markup)
    const based = (view: typeof before) => ({
      id,
      baseRevision: view.revision,
      request: view.request,
      seen: [view.seen],
      changeId: next(),
    })
    const refused = (name: string, why: string, result: unknown) =>
      record(name, why, isRefusal(result) ? result.refused : 'accepted')
    const search = good(await editor.act('fetch', { ...query, place: 'pdf.search {"query":"AB"}' }))
    record('selected glyphs', quads, search.objects?.[0]?.pdf?.match?.quads)
    record(
      'guidance',
      true,
      good(await viewer.act('fetch', { id, what: 'outline' })).notes?.some(
        (note) => note.includes('pdf.markup') && all.every((item) => note.includes(item.edit)),
      ),
    )
    record('no previous marks', [], inspect(before))
    refused('other tenant', 'not_found', await outsider.act('fetch', query))
    const selection = { revision: 0, page: 1, quads }
    for (const op of all)
      refused(
        'viewer ' + op.edit,
        'not_allowed',
        await viewer.act('edit', { ...based(await read(viewer)), edits: [{ ...selection, ...op }] }),
      )
    for (const [name, why, bad] of [
      ['forged', 'invalid', { ...mark, quads: [[56, 40, 56, 53, 36, 52, 36, 40]] }],
      ['invalid color', 'invalid', { ...mark, color: 'red' }],
      ['width', 'invalid', { ...under, style: { ...under.style, thickness: 0 } }],
      ['unknown style', 'invalid', { ...strike, style: { ...strike.style, extra: 1 } }],
      ['duplicate glyph', 'invalid', { ...under, quads: quads.concat(quads) }],
      ['different revision', 'changed_since', { ...strike, revision: 2 }],
      ['unsupported page', 'deleted', { ...strike, page: 3 }],
    ] as const)
      refused(name, why, await editor.act('edit', { ...based(await read(editor)), edits: [{ ...selection, ...bad }] }))
    refused(
      'rollback',
      'invalid',
      await editor.act('edit', {
        ...based(await read(editor)),
        edits: [
          { ...selection, ...under },
          { ...selection, ...mark, quads: quads.slice().reverse() },
        ],
      }),
    )
    record('atomic refusal', [0, []], [(await read(viewer)).revision, inspect(await read(viewer))])
    const expected = all.map((op) => ({ kind: op.edit, quads, ...('style' in op ? op.style : { color: op.color }) }))
    const changes: string[] = []
    for (const [revision, op] of all.entries()) {
      const stale = await read(peer)
      const edits = [{ ...selection, ...op, revision }]
      const now = await read(editor)
      const request = good(editor.prepare('edit', { ...based(now), edits }))
      const result = good(await request.send())
      changes.push(idIn(result, 'change'))
      record(
        'retry ' + op.edit,
        [revision + 1, true],
        [result.revision, good(await request.send()).change === result.change],
      )
      record(
        'summary ' + op.edit,
        true,
        result.changes?.some((item) => item.text?.includes(op.edit)),
      )
      record('viewer ' + op.edit + ' geometry', expected.slice(0, revision + 1), inspect(await read(viewer)))
      refused('stale ' + op.edit, 'changed_since', await peer.act('edit', { ...based(stale), edits }))
    }
    const one = good(await viewer.act('fetch', { ...query, limit: 1 }))
    record('cursor', expected.slice(1), inspect(good(await viewer.act('fetch', { ...query, after: one.next }))))
    record(
      'separate comparison',
      ['highlight', 'strike', 'underline'],
      good(await editor.act('fetch', { id, what: 'comparison', since: 0 }))
        .differences?.map((item) => item.category)
        .sort(),
    )
    const restarted = await restart()
    record('restart', expected, inspect(await read(restarted)))
    const saved = await download(restarted, 'pdf')
    const raw = saved.toString('latin1')
    record(
      'appearance streams',
      [true, true, true, 3, true],
      [
        raw.includes('/Subtype /Highlight'),
        raw.includes('/Subtype /Underline'),
        raw.includes('/Subtype /StrikeOut'),
        raw.match(/\/Subtype \/Form\b/g)?.length,
        raw.includes('(A) Tj (B AB) Tj'),
      ],
    )
    record('source glyphs intact', quads, good(good(openPdf(saved)).search({ query: 'AB' }))[0]?.quads)
    const undo = async (change: string) =>
      idIn(good(await restarted.act('undo', { of: [change], changeId: next() })), 'change')
    for (const [i, change] of [...changes.entries()].reverse()) {
      const restored = await undo(change)
      record('undo ' + i, expected.slice(0, i), inspect(await read(restarted)))
      const again = await undo(restored)
      record('redo ' + i, expected.slice(0, i + 1), inspect(await read(restarted)))
      await undo(again)
    }
    record('original', true, (await download(restarted, 'original')).equals(selectablePdf()))
  })
}
it('L09 marks rotated PDF glyphs with highlight, baseline and strikeout through the installed client [cap:PD-29] [cap:PD-30] [cap:PD-31] [cap:CMD-PDF-HIGHLIGHT] [cap:CMD-PDF-UNDERLINE] [cap:CMD-PDF-STRIKE]', async () => {
  expect((await compare().sdk()).at(-1)).toBe(true)
}, 120000)
it('L09 checks markup permissions, conflicting revisions, print appearances and independent undo over HTTP and MCP [cap:PD-29] [cap:PD-30] [cap:PD-31] [cap:CMD-PDF-HIGHLIGHT] [cap:CMD-PDF-UNDERLINE] [cap:CMD-PDF-STRIKE]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 120000)
