import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { initialCommands } from './registered-commands.cases.ts'
import { pageBytes } from './physical-page.cases.ts'

function accept<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const bookmark = { edit: 'setBookmarks', entries: [{ title: 'Second', page: 2, depth: 0 }] } as const
const link = { edit: 'setLinkTarget', id: 'l_8g0R', target: 1 } as const
const open = () => accept(openPdf(pageBytes(1, false, true, true)))

it('A08 offers one revision-bound batch for all registered PDF edits to editors only [cap:CMD-PDF-SET-BOOKMARKS] [cap:CMD-PDF-SET-LINK-TARGET]', () => {
  const document = open()
  expect(initialCommands()).toEqual(['imageRotation', bookmark.edit, link.edit])
  for (const role of ['viewer', 'commenter'] as const)
    expect(document.edit(role, shelfContext())).toHaveProperty('refused', 'not_allowed')
  const draft = accept(document.edit('editor', shelfContext()))
  expect(Object.keys(draft)).toContain('editAt')
  expect(draft.editAt(0, [bookmark, link])).toBe(1)
  expect(draft.history()).toMatchObject({ revision: 1, undo: { edit: 'batch' }, redo: null })
})

it('A08 rolls back a PDF link before an invalid outline and an outline before a missing link [cap:CMD-PDF-SET-BOOKMARKS] [cap:CMD-PDF-SET-LINK-TARGET]', () => {
  const draft = accept(open().edit('owner', shelfContext()))
  const read = () => ({
    bytes: accept(draft.save()),
    history: draft.history(),
    links: draft.links(),
    bookmarks: draft.bookmarks(),
  })
  expect(draft.setBookmarks({ revision: 0, entries: [] })).toBe(1)
  expect(draft.undo()).toBe(2)
  const before = read()
  expect(
    draft.editAt(2, [link, { edit: 'setBookmarks', entries: [{ title: 'Orphan', page: 1, depth: 1 }] }]),
  ).toHaveProperty('refused', 'invalid')
  expect(read()).toEqual(before)
  expect(draft.editAt(2, [bookmark, { ...link, id: 'l_99g0R' }])).toHaveProperty('refused', 'deleted')
  expect(read()).toEqual(before)
  expect(draft.editAt(2, [link, { ...link, target: 2 }])).toBe(2)
  expect(read()).toEqual(before)
  expect(draft.redo()).toBe(3)
  expect(draft.bookmarks()).toEqual([])
})

it('A08 reopens both PDF changes and retries the batch, undo and redo once [cap:CMD-PDF-SET-BOOKMARKS] [cap:CMD-PDF-SET-LINK-TARGET]', () => {
  const draft = accept(open().edit('editor', shelfContext()))
  const original = accept(draft.save())
  const batch = [link, { ...link, target: 2 }, bookmark, link]
  expect(draft.editAt(0, batch)).toBe(1)
  const changed = accept(draft.save())
  const history = draft.history()
  expect(draft.editAt(0, batch)).toBe(1)
  expect(draft.editAt(0, [{ ...link, target: 2 }])).toHaveProperty('refused', 'changed_since')
  expect(draft.history()).toEqual(history)
  const reopened = accept(openPdf(changed))
  expect(reopened.bookmarks()).toEqual(bookmark.entries)
  expect(reopened.links()).toMatchObject([{ id: link.id, target: link.target, page: 1 }])
  if (history.undo === null) throw new Error('Missing batch change')
  const undo = { revision: 1, direction: 'undo', change: history.undo.change } as const
  expect(draft.historyStep(undo)).toBe(2)
  expect(draft.historyStep(undo)).toBe(2)
  expect(draft.history().undo).toBeNull()
  expect(draft.save()).toEqual(original)
  const redo = { ...undo, revision: 2, direction: 'redo' } as const
  expect(draft.historyStep(redo)).toBe(3)
  expect(draft.historyStep(redo)).toBe(3)
  expect(draft.save()).toEqual(changed)
  expect(draft.setLinkTarget({ revision: 3, id: link.id, target: 2 })).toBe(4)
  expect(draft.undo()).toBe(5)
  expect(draft.save()).toEqual(changed)
  expect(draft.undo()).toBe(6)
  expect(draft.save()).toEqual(original)
})

it('A08 refuses malformed PDF batches and exhausted identities before publication [cap:CMD-PDF-SET-BOOKMARKS] [cap:CMD-PDF-SET-LINK-TARGET]', () => {
  const draft = accept(open().edit('editor', shelfContext()))
  const before = draft.save()
  const extra = { ...link, revision: 0 }
  for (const batch of [[], [bookmark, extra], Array.from({ length: 1001 }, () => link)])
    expect(draft.editAt(0, batch)).toHaveProperty('refused', 'invalid')
  expect(draft.editAt(-1, [link])).toHaveProperty('refused', 'invalid')
  expect(draft.editAt(1, [bookmark])).toHaveProperty('refused', 'changed_since')
  expect(draft.save()).toEqual(before)
  expect(draft.history()).toEqual({ revision: 0, undo: null, redo: null })
  expect(
    draft.editAt(
      0,
      Array.from({ length: 1000 }, () => link),
    ),
  ).toBe(1)
  const bad = accept(open().edit('editor', { ...shelfContext(), ids: { next: () => '' } }))
  expect(bad.editAt(0, [bookmark, link])).toHaveProperty('refused', 'invalid')
  expect(bad.save()).toEqual(before)
  expect(bad.history().revision).toBe(0)
})
