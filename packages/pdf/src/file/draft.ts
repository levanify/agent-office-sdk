import { atLeast, isRefusal, refuse, type Context, type Refusal, type Role, type Undo, type Prepared } from '@office/core'
import { setLayer } from '../edits/layers/set-layer.ts'
import { LayerUpdate, matches, SetLayer, updated, type Layer, type LayerWriter } from '../model/layers.ts'
import { checkLayerContent } from './content.ts'
import type { Groups } from './optional-content.ts'
import { setLinkTarget } from '../edits/links/set-link-target.ts'
import { Retarget, SetLinkTarget, type LinkWriter, type PageLink } from '../model/links.ts'
import { visibleLinks, type Annotation } from './page-links.ts'
import { setBookmarks } from '../edits/outline/set-bookmarks.ts'
import { restoreBookmarks } from '../edits/undo/restore-bookmarks.ts'
import { Outline, pageId, Replacement, same, SetBookmarks, type Bookmark, type OutlineWriter } from '../model/outline.ts'
import type { ObjectFile } from './objects.ts'
import { readOutline } from './outlines.ts'
import type { Sheet } from './page-tree.ts'
import { baseObjects, savePdf } from './save-pdf.ts'

type Writer = LayerWriter & LinkWriter & OutlineWriter
export interface PdfDraft {
  readonly layers: () => readonly Layer[]
  readonly setLayer: (request: SetLayer) => number | Refusal
  readonly setLinkTarget: (request: SetLinkTarget) => number | Refusal
  readonly links: () => readonly PageLink[]
  readonly setBookmarks: (request: SetBookmarks) => number | Refusal
  readonly bookmarks: () => readonly Bookmark[]
  readonly undo: () => number | Refusal
  readonly redo: () => number | Refusal
  readonly save: () => Uint8Array | Refusal
}

export function draft(file: ObjectFile, pages: readonly Sheet[], annotations: readonly Annotation[], groups: Groups, role: Role, context: Context): PdfDraft | Refusal {
  if (!atLeast(role, setBookmarks.role)) return refuse('not_allowed', 'Editing this PDF requires editor access')
  if (groups.size > 0) {
    const failure = checkLayerContent(pages, file.resolve)
    if (failure !== undefined) return failure
  }
  const data = readOutline(file, pages)
  if (isRefusal(data)) return data
  const bodies = baseObjects(file, data.objects)
  if (isRefusal(bodies)) return bodies
  const targets = pages.map((page) => pageId(page.id))
  const initial = Outline.parse(data.entries.map(({ title, page, depth }) => ({ title, depth, target: targets[page - 1] })))
  let outline = initial, revision = 0
  const numbers = new Map(targets.map((id, i) => [id, i + 1]))
  const links = new Map(annotations.map(({ id, target }) => [id, pageId(pages[target - 1]?.id ?? '')]))
  let layers: readonly Layer[] = [...groups.values()]
  const state: Writer = {
    get layers() { return layers },
    changeLayer: (update) => { layers = updated(layers, update) },
    targets, links,
    get outline() { return outline },
    replace: (value) => { outline = value },
    repoint: (id, page) => { links.set(id, page) },
  }
  const bookmarks = () => outline.map(({ title, depth, target }) => ({ title, depth, page: numbers.get(target) ?? 0 }))
  const current = () => annotations.map((item) => {
    const target = links.get(item.id), page = target === undefined ? undefined : numbers.get(target)
    return page === undefined || page === item.target ? item : { ...item, target: page }
  })
  const past: Undo<Writer>[] = [], future: Undo<Writer>[] = []
  function apply(ready: Prepared<Writer>, base: number, unchanged: boolean): number | Refusal {
    if (base <= revision && unchanged) return revision
    if (base !== revision) return refuse('changed_since', 'Read the current revision before editing')
    const inverse = ready.run(state)
    if (isRefusal(inverse)) return inverse
    past.push(inverse)
    future.length = 0
    return ++revision
  }
  function travel(redo: boolean): number | Refusal {
    const from = redo ? future : past, to = redo ? past : future, step = from.at(-1)
    if (step === undefined) return refuse('invalid', 'There is no such change')
    const prepared = step.edit === setLayer.name ? setLayer.confirm(state, step.recorded) : step.edit === setLinkTarget.name ? setLinkTarget.confirm(state, step.recorded) : restoreBookmarks.confirm(state, step.recorded)
    if (isRefusal(prepared)) return prepared
    const inverse = prepared.run(state)
    if (isRefusal(inverse)) return inverse
    from.pop()
    to.push(inverse)
    return ++revision
  }
  return {
    layers: () => layers.map((item) => ({ ...item })),
    setLayer: (request) => {
      const parsed = SetLayer.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose a layer, visibility or position and a revision')
      const { revision: base, ...change } = parsed.data
      const ready = setLayer.prepare(state, change, context)
      if (isRefusal(ready)) return ready
      const { before, after } = LayerUpdate.parse(ready.recorded)
      return apply(ready, base, before.next === after.next && before.view === after.view && before.print === after.print)
    },
    bookmarks,
    setBookmarks: (request) => {
      const parsed = SetBookmarks.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose valid bookmark titles, pages, depths and a revision')
      const ready = setBookmarks.prepare(state, parsed.data.entries, context)
      if (isRefusal(ready)) return ready
      const { after } = Replacement.parse(ready.recorded)
      return apply(ready, parsed.data.revision, same(after, outline))
    },
    links: () => visibleLinks(current()),
    setLinkTarget: (request) => {
      const parsed = SetLinkTarget.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose a link, page and revision')
      const { id, target, revision: base } = parsed.data
      const ready = setLinkTarget.prepare(state, { id, target }, context)
      if (isRefusal(ready)) return ready
      const { before, after } = Retarget.parse(ready.recorded)
      return apply(ready, base, before === after)
    },
    undo: () => travel(false),
    redo: () => travel(true),
    save: () => {
      const changed = current().filter((item, index) => item !== annotations[index])
      const original = [...groups.values()].every((item, i) => {
        const layer = layers[i]
        return layer !== undefined && item.id === layer.id && matches(item, layer)
      })
      return original && same(initial, outline) && changed.length === 0 ? file.bytes.slice() : savePdf(file, pages, bodies, bookmarks(), changed, groups, layers)
    },
  }
}
