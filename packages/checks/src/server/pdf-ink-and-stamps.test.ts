import { isRefusal, type OfficeActionClient } from '@office/core'
import { openPdf } from '@office/pdf'
import { expect, it } from 'vitest'
import { pdfEdits } from './pdf-edits.ts'
import { selectablePdf } from './selectable-pdf.cases.ts'
import { good, idIn } from './test-office.ts'

const stroke = { color: '#1647B4', width: 4 }
const paths = [
  [
    { x: 10, y: 20, pressure: 0 },
    { x: 20, y: 40, pressure: 0.5 },
    { x: 30, y: 26, pressure: 1 },
  ],
]
const box = { x: 10, y: 80, width: 72, height: 30 }
const ink = { edit: 'ink', paths, stroke }
const seal = { edit: 'stamp', template: 'RECEIVED', date: '2024-02-29', box }
const all = [ink, seal]
function compare() {
  return pdfEdits(selectablePdf(), async ({ id, editor, viewer, peer, outsider, next, restart, record, download }) => {
    for (const { edit } of all) {
      const ask = { id, what: 'capabilities', place: 'pdf.' + edit } as const
      const response = await editor.act('fetch', ask)
      expect(isRefusal(response)).toBe(false)
      const operation = good(response).operations?.[0]
      record(
        'annotation discovery ' + edit,
        ['editor', 1, 'allowed', 'denied'],
        [
          operation?.role,
          operation?.version,
          operation?.permission,
          good(await viewer.act('fetch', ask)).operations?.[0]?.permission,
        ],
      )
    }
    const query = { id, what: 'object', place: 'pdf.annotations 1' } as const
    const read = async (who: OfficeActionClient) => good(await who.act('fetch', query))
    const before = await read(editor)
    const inspect = (view: typeof before) => view.objects?.map((item) => item.pdf?.annotation)
    const based = (view: typeof before) => ({
      id,
      baseRevision: view.revision,
      request: view.request,
      seen: [view.seen],
      changeId: next(),
    })
    const refused = (name: string, why: string, result: unknown) =>
      record(name, why, isRefusal(result) ? result.refused : 'accepted')
    record(
      'guidance',
      true,
      good(await viewer.act('fetch', { id, what: 'outline' })).notes?.some(
        (note) => note.includes('pdf.annotations') && all.every((item) => note.includes(item.edit)),
      ),
    )
    record('no previous annotations', [], inspect(before))
    refused('other tenant', 'not_found', await outsider.act('fetch', query))
    const selection = { revision: 0, page: 1 }
    for (const op of all)
      refused(
        'viewer ' + op.edit,
        'not_allowed',
        await viewer.act('edit', { ...based(await read(viewer)), edits: [{ ...selection, ...op }] }),
      )
    for (const [name, why, bad] of [
      ['outside page', 'invalid', { ...seal, box: { ...box, x: 70 } }],
      [
        'pressure',
        'invalid',
        {
          ...ink,
          paths: [
            [
              { x: 2, y: 4, pressure: 1.5 },
              { x: 5, y: 4, pressure: 1 },
            ],
          ],
        },
      ],
      ['width', 'invalid', { ...ink, stroke: { ...stroke, width: 0 } }],
      ['date', 'invalid', { ...seal, date: '2026-02-31' }],
      ['not a signature', 'invalid', { ...seal, verified: true }],
      ['different revision', 'changed_since', { ...ink, revision: 2 }],
      ['no page', 'deleted', { ...seal, page: 3 }],
      ['no drawing', 'deleted', { ...ink, id: 'a_52' }],
    ] as const)
      refused(name, why, await editor.act('edit', { ...based(await read(editor)), edits: [{ ...selection, ...bad }] }))
    refused(
      'rollback',
      'invalid',
      await editor.act('edit', {
        ...based(await read(editor)),
        edits: [
          { ...selection, ...ink },
          { ...selection, ...seal, date: '' },
        ],
      }),
    )
    record('atomic refusal', [0, []], [(await read(viewer)).revision, inspect(await read(viewer))])
    const expected = [
      { kind: 'ink', paths, stroke },
      { kind: 'stamp', template: seal.template, date: seal.date, verified: false, box },
    ]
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
      ['ink', 'stamp'],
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
      [true, true, true, 2, true],
      [
        raw.includes('/Subtype /Ink'),
        raw.includes('/Subtype /Stamp'),
        !raw.includes('/Sig'),
        raw.match(/\/Subtype \/Form\b/g)?.length,
        raw.includes('(A) Tj (B AB) Tj'),
      ],
    )
    const snapshot: { readonly annotations: () => readonly unknown[] } = good(openPdf(saved))
    record(
      'reopen',
      [
        { id: 'a_1', page: 1, ...expected[0] },
        { id: 'a_2', page: 1, ...expected[1] },
      ],
      snapshot.annotations(),
    )
    const undo = async (change: string) =>
      idIn(good(await restarted.act('undo', { of: [change], changeId: next() })), 'change')
    for (const [revision, edit] of [
      { ...ink, id: 'a_1', stroke: { ...stroke, width: 2 } },
      { ...seal, id: 'a_2', template: 'DRAFT' },
    ].entries()) {
      const now = await read(restarted)
      const command = { ...edit, page: 1, revision: now.revision }
      const changed = good(await restarted.act('edit', { ...based(now), edits: [command] }))
      const after = await read(restarted)
      record(
        'revised ' + edit.edit,
        revision === 0 ? { ...expected[0], stroke: { ...stroke, width: 2 } } : { ...expected[1], template: 'DRAFT' },
        inspect(after)?.[revision],
      )
      await undo(idIn(changed, 'change'))
      record('restore ' + edit.edit, expected, inspect(await read(restarted)))
    }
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
it('L09 draws and revises pressure ink and dated stamps through the installed client [cap:PD-32] [cap:PD-33] [cap:CMD-PDF-INK] [cap:CMD-PDF-STAMP]', async () => {
  expect((await compare().sdk()).at(-1)).toBe(true)
}, 120000)
it('L09 checks ink and stamp permissions, conflicting revisions, print appearances and independent undo over HTTP and MCP [cap:PD-32] [cap:PD-33] [cap:CMD-PDF-INK] [cap:CMD-PDF-STAMP]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 120000)
