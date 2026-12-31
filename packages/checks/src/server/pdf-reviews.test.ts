import { isRefusal, type OfficeActionClient } from '@office/core'
import { openPdf } from '@office/pdf'
import { expect, it } from 'vitest'
import { pdfEdits } from './pdf-edits.ts'
import { selectablePdf } from './selectable-pdf.cases.ts'
import { good, idIn } from './test-office.ts'

function compare() {
  return pdfEdits(
    selectablePdf(),
    async ({ id, editor, viewer, reviewer, outsider, next, restart, record, download }) => {
      const commenter = await reviewer()
      for (const [edit, role] of [
        ['replyAnnotation', 'commenter'],
        ['reviewAnnotation', 'editor'],
      ] as const) {
        const ask = { id, what: 'capabilities', place: 'pdf.' + edit } as const
        const response = await editor.act('fetch', ask)
        expect(isRefusal(response)).toBe(false)
        const op = good(response).operations?.[0]
        record(
          'review permission ' + edit,
          [role, 1, 'allowed', role === 'editor' ? 'denied' : 'allowed', 'denied'],
          [
            op?.role,
            op?.version,
            op?.permission,
            good(await commenter.act('fetch', ask)).operations?.[0]?.permission,
            good(await viewer.act('fetch', ask)).operations?.[0]?.permission,
          ],
        )
      }
      const query = { id, what: 'object', place: 'pdf.reviews 1' } as const
      const read = async (who: OfficeActionClient) => good(await who.act('fetch', query))
      const before = await read(editor)
      const based = (view: typeof before) => ({
        id,
        request: view.request,
        seen: [view.seen],
        baseRevision: view.revision,
        changeId: next(),
      })
      const threads = (view: typeof before) => view.objects?.map((o) => o.pdf?.review)
      const first = (view: typeof before) => threads(view)?.find((t) => t?.annotation === 'k_1')
      const refused = (name: string, why: string, result: unknown) =>
        record(name, why, isRefusal(result) ? result.refused : 'accepted')
      record(
        'agent guidance',
        true,
        good(await viewer.act('fetch', { id, what: 'outline' })).notes?.some((text) =>
          ['pdf.reviews', 'replyAnnotation', 'reviewAnnotation'].every((n) => text.includes(n)),
        ),
      )
      refused('foreign read', 'not_found', await outsider.act('fetch', query))
      const selection = { revision: 0, page: 1 }
      const ink = {
        edit: 'ink',
        ...selection,
        paths: [
          [
            { x: 12, y: 24, pressure: 0.1 },
            { x: 22, y: 28, pressure: 0.7 },
          ],
        ],
        stroke: { width: 2, color: '#000099' },
      }
      const highlight = {
        edit: 'highlight',
        ...selection,
        color: '#FFFF00',
        quads: [
          [56, 40, 56, 52, 36, 52, 36, 40],
          [56, 52, 56, 64, 36, 64, 36, 52],
        ],
      }
      good(await editor.act('edit', { ...based(before), edits: [ink, highlight] }))
      const target = { annotation: 'k_1', revision: 1 }
      const note = { edit: 'replyAnnotation', ...target, reply: 'Check (A) & B' }
      const decision = { edit: 'reviewAnnotation', ...target, state: 'accepted' }
      const baseline = await read(commenter)
      record(
        'new threads',
        [
          ['a_1', 'open', 0],
          ['k_1', 'open', 0],
        ],
        threads(baseline)
          ?.map((t) => [t?.annotation, t?.state, t?.entries.length])
          .sort(),
      )
      const one = good(await viewer.act('fetch', { ...query, limit: 1 }))
      record(
        'next annotation',
        true,
        one.next !== undefined &&
          threads(good(await viewer.act('fetch', { ...query, after: one.next })))?.[0]?.thread !==
            threads(one)?.[0]?.thread,
      )
      refused('foreign session', 'other_request', await outsider.act('edit', { ...based(baseline), edits: [note] }))
      const own = good(await outsider.act('search', {}))
      refused(
        'foreign reply',
        'not_found',
        await outsider.act('edit', { ...based(baseline), request: own.request, seen: [own.seen], edits: [note] }),
      )
      refused('viewer reply', 'not_allowed', await viewer.act('edit', { ...based(await read(viewer)), edits: [note] }))
      refused('commenter review', 'not_allowed', await commenter.act('edit', { ...based(baseline), edits: [decision] }))
      refused(
        'mixed permissions',
        'not_allowed',
        await commenter.act('edit', { ...based(baseline), edits: [note, decision] }),
      )
      for (const [name, why, edit] of [
        ['forge state', 'invalid', { ...note, state: 'accepted' }],
        ['forge author', 'invalid', { ...note, author: 'boss' }],
        ['spoof time', 'invalid', { ...note, at: 'yesterday' }],
        ['blank', 'invalid', { ...note, reply: ' ' }],
        ['too long', 'invalid', { ...note, reply: 'x'.repeat(193) }],
        ['missing', 'deleted', { ...note, annotation: 'k_17' }],
        ['wrong revision', 'changed_since', { ...note, revision: 0 }],
      ] as const) {
        refused(name, why, await commenter.act('edit', { ...based(baseline), edits: [edit] }))
      }
      const stale = await read(editor)
      refused('rollback', 'invalid', await editor.act('edit', { ...based(stale), edits: [decision, decision] }))
      record('atomic refusal', [1, []], [stale.revision, first(await read(viewer))?.entries])
      const req = good(commenter.prepare('edit', { ...based(baseline), edits: [note] }))
      const result = good(await req.send())
      record(
        'reply retry',
        [2, true, true],
        [
          result.revision,
          good(await req.send()).change === result.change,
          result.changes?.some((c) => c.text?.includes('replyAnnotation')),
        ],
      )
      refused('concurrent state', 'changed_since', await editor.act('edit', { ...based(stale), edits: [decision] }))
      const undo = async (who: OfficeActionClient, of: string) =>
        idIn(good(await who.act('undo', { of: [of], changeId: next() })), 'change')
      const entry = idIn(result, 'change')
      const restored = await undo(commenter, entry)
      record('undo own reply', [], first(await read(viewer))?.entries)
      await undo(commenter, restored)
      const current = first(await read(editor))
      record(
        'redo own reply',
        ['open', 'reviewer', note.reply, true],
        [current?.state, current?.entries[0]?.author, current?.entries[0]?.reply, Boolean(current?.entries[0]?.at)],
      )
      const transition = async (state: string) => {
        const view = await read(editor)
        const prepared = good(
          editor.prepare('edit', { ...based(view), edits: [{ ...decision, revision: view.revision, state }] }),
        )
        const res = good(await prepared.send())
        record('review retry ' + state, true, res.change === good(await prepared.send()).change)
        return idIn(res, 'change')
      }
      const accepted = await transition('accepted')
      refused(
        'commenter cannot undo review',
        'not_allowed',
        await commenter.act('undo', { of: [accepted], changeId: next() }),
      )
      const back = await undo(editor, accepted)
      record('undo review', 'open', first(await read(viewer))?.state)
      await undo(editor, back)
      record('redo review', 'accepted', first(await read(viewer))?.state)
      await transition('resolved')
      await transition('open')
      const thread = first(await read(viewer))
      record(
        'history',
        [
          ['reviewer', 'open', 'open'],
          ['writer', 'open', 'accepted'],
          ['writer', 'accepted', 'resolved'],
          ['writer', 'resolved', 'open'],
        ],
        thread?.entries.map((e) => [e.author, e.before, e.state]),
      )
      record(
        'same thread',
        true,
        thread?.thread === first(baseline)?.thread && new Set(thread?.entries.map((e) => e.id)).size === 4,
      )
      record(
        'review comparison',
        true,
        good(await editor.act('fetch', { id, what: 'comparison', since: 1 })).differences?.some(
          (item) => item.category === 'review',
        ),
      )
      const client = await restart()
      record('restart', true, JSON.stringify(first(await read(client))) === JSON.stringify(thread))
      const bytes = await download(client, 'pdf')
      const text = bytes.toString('latin1')
      record(
        'native replies',
        [4, 4, true],
        [
          text.match(/\/IRT \d+ 0 R/g)?.length,
          text.match(/\/Subtype \/Text\b/g)?.length,
          text.includes('(A) Tj (B AB) Tj'),
        ],
      )
      const reopened = good(openPdf(bytes))
      const item = reopened.reviews().find((e) => e.annotation === 'k_1')
      record(
        'reopen',
        true,
        item?.thread === thread?.thread && JSON.stringify(item?.entries) === JSON.stringify(thread?.entries),
      )
    },
  )
}
it('L09 reviews PDF annotations, restores a previous decision and reopens replies with the installed client [cap:PD-34] [cap:CMD-PDF-REPLY-ANNOTATION] [cap:CMD-PDF-REVIEW-ANNOTATION]', async () => {
  expect((await compare().sdk()).at(-1)).toBe(true)
})
it('L09 enforces PDF reply and review roles, rollback, retry and undo through HTTP and MCP [cap:PD-34] [cap:CMD-PDF-REPLY-ANNOTATION] [cap:CMD-PDF-REVIEW-ANNOTATION]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
})
