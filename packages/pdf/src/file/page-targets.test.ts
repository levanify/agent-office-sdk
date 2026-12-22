import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { setBookmarks } from '../edits/outline/set-bookmarks.ts'
import { setLinkTarget } from '../edits/links/set-link-target.ts'
import { pageId, type Outline } from '../model/outline.ts'
import { openPdf } from '../public.ts'
import { initialCommands } from './registered-commands.cases.ts'
import { pageBytes } from './physical-page.cases.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
function usePdf(bytes: Uint8Array) {
  const file = accepted(openPdf(bytes))
  const draft = accepted(file.edit('editor', shelfContext()))
  const targets = Array.from({ length: file.count }, (_, i) =>
    pageId(accepted(file.navigate({ page: i + 1, zoom: 1 })).id),
  )
  return { draft, targets }
}
it('A04 preserves both PDF destination IDs after prepending a page [cap:CMD-PDF-SET-BOOKMARKS] [cap:CMD-PDF-SET-LINK-TARGET]', () => {
  expect(initialCommands()).toEqual(['imageRotation', 'setBookmarks', 'setLinkTarget'])
  const { draft, targets } = usePdf(pageBytes(1, false, true, true))
  const [link] = draft.links(),
    [first, second] = targets
  if (link === undefined || first === undefined || second === undefined) throw Error('Expected two pages and a link')
  const links = new Map([[link.id, second]])
  const context = shelfContext()
  const outline: Outline = []
  const bookmark = accepted(
    setBookmarks.prepare({ outline, targets }, [{ title: 'Destination', page: 2, depth: 0 }], context),
  )
  const repoint = accepted(setLinkTarget.prepare({ targets, links }, { id: link.id, target: 1 }, context))
  const shifted = [pageId('9 0 R'), ...targets]
  const output: Outline[] = []
  const change = accepted(setBookmarks.confirm({ outline, targets: shifted }, structuredClone(bookmark.recorded)))
  accepted(change.run({ outline, targets: shifted, replace: (entries) => output.push(entries) }))
  const route = accepted(setLinkTarget.confirm({ targets: shifted, links }, structuredClone(repoint.recorded)))
  accepted(route.run({ targets: shifted, links, repoint: (id, page) => links.set(id, page) }))
  expect(output).toEqual([[{ title: 'Destination', depth: 0, target: second }]])
  expect(links.get(link.id)).toBe(first)
  expect(shifted.indexOf(first)).toBe(1)
  expect(shifted.indexOf(second)).toBe(2)
})
it('A11 refuses missing and foreign PDF links and bookmark pages without history [cap:CMD-PDF-SET-BOOKMARKS] [cap:CMD-PDF-SET-LINK-TARGET]', () => {
  const bytes = pageBytes(1, false, true, true)
  const { draft } = usePdf(bytes)
  const { draft: other } = usePdf(pageBytes(1, false, false, true))
  const [link] = other.links()
  if (link === undefined) throw Error('Missing foreign link')
  expect(other.setLinkTarget({ revision: 0, id: link.id, target: 1 })).toBe(1)
  expect(draft.setLinkTarget({ revision: 0, id: link.id, target: 1 })).toHaveProperty('refused', 'deleted')
  expect(draft.setLinkTarget({ revision: 0, id: 'l_absent', target: 1 })).toHaveProperty('refused', 'deleted')
  expect(draft.setLinkTarget({ revision: 0, id: 'l_8g0R', target: 3 })).toHaveProperty('refused', 'invalid')
  const entries = [{ title: 'Other page', page: 2, depth: 0 }]
  expect(draft.setBookmarks({ revision: 0, entries: [{ title: 'Absent', page: 3, depth: 0 }] })).toHaveProperty(
    'refused',
    'invalid',
  )
  expect(draft.history()).toEqual({ revision: 0, undo: null, redo: null })
  expect(draft.save()).toEqual(bytes)
  expect(draft.setBookmarks({ revision: 0, entries })).toBe(1)
  const source = String.fromCharCode(...pageBytes(1, false, false, false))
  const fewer = Uint8Array.from(source.replace('/Count 2 /Kids [3 0 R 4 0 R]', '/Count 1 /Kids [3 0 R      ]'), (c) =>
    c.charCodeAt(0),
  )
  const { draft: single, targets } = usePdf(fewer)
  expect(targets).toHaveLength(1)
  expect(single.setBookmarks({ revision: 0, entries })).toHaveProperty('refused', 'invalid')
  expect(single.save()).toEqual(fewer)
  expect(single.history()).toEqual({ revision: 0, undo: null, redo: null })
})
