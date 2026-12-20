import { atLeast, isRefusal, refuse, type Context, type Refusal, type Role, type Undo } from '@office/core'
import { setBookmarks } from '../edits/outline/set-bookmarks.ts'
import { restoreBookmarks } from '../edits/undo/restore-bookmarks.ts'
import { Outline, pageId, Replacement, same, SetBookmarks, type Bookmark, type OutlineWriter } from '../model/outline.ts'
import type { ObjectFile } from './objects.ts'
import { readOutline } from './outlines.ts'
import type { Sheet } from './page-tree.ts'
import { baseObjects, savePdf } from './save-pdf.ts'

export interface PdfDraft {
  readonly setBookmarks: (request: SetBookmarks) => number | Refusal
  readonly bookmarks: () => readonly Bookmark[]
  readonly undo: () => number | Refusal
  readonly redo: () => number | Refusal
  readonly save: () => Uint8Array | Refusal
}

export function draft(file: ObjectFile, pages: readonly Sheet[], role: Role, context: Context): PdfDraft | Refusal {
  if (!atLeast(role, setBookmarks.role)) return refuse('not_allowed', 'Editing this PDF requires editor access')
  const data = readOutline(file, pages)
  if (isRefusal(data)) return data
  const bodies = baseObjects(file, data.objects)
  if (isRefusal(bodies)) return bodies
  const targets = pages.map((page) => pageId(page.id))
  const initial = Outline.parse(data.entries.map(({ title, page, depth }) => ({ title, depth, target: targets[page - 1] })))
  let outline = initial, revision = 0
  const state: OutlineWriter = { targets, get outline() { return outline }, replace: (value) => { outline = value } }
  const bookmarks = () => outline.map(({ title, depth, target }) => ({ title, depth, page: targets.indexOf(target) + 1 }))
  const past: Undo<OutlineWriter>[] = [], future: Undo<OutlineWriter>[] = []
  function travel(redo: boolean): number | Refusal {
    const from = redo ? future : past, to = redo ? past : future, step = from.at(-1)
    if (step === undefined) return refuse('invalid', 'There is no such change')
    const prepared = restoreBookmarks.confirm(state, step.recorded)
    if (isRefusal(prepared)) return prepared
    const inverse = prepared.run(state)
    if (isRefusal(inverse)) return inverse
    from.pop()
    to.push(inverse)
    return ++revision
  }
  return {
    bookmarks,
    setBookmarks: (request) => {
      const parsed = SetBookmarks.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose valid bookmark titles, pages, depths and a revision')
      const ready = setBookmarks.prepare(state, parsed.data.entries, context)
      if (isRefusal(ready)) return ready
      const { after } = Replacement.parse(ready.recorded)
      if (parsed.data.revision <= revision && same(after, outline)) return revision
      if (parsed.data.revision !== revision) return refuse('changed_since', 'Read the current outline before replacing it')
      const inverse = ready.run(state)
      if (isRefusal(inverse)) return inverse
      past.push(inverse)
      future.length = 0
      return ++revision
    },
    undo: () => travel(false),
    redo: () => travel(true),
    save: () => same(initial, outline) ? file.bytes.slice() : savePdf(file, pages, bodies, bookmarks()),
  }
}
