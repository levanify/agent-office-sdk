import { navigationBatch, type PdfEdit, type NavigationBatch } from './navigation-batch.ts'
import { atLeast, ChangeId, isRefusal, refuse } from '@office/core'
import type { Context, Refusal, Role, Undo, Prepared } from '@office/core'
import { HistoryStep, type PdfChange, type PdfHistory } from '../model/history.ts'
import { replaceText } from '../edits/text/replace-text.ts'
import { Batch, ReplacePlan, ReplaceQuery, selectHits } from '../model/replacement.ts'
import { editText } from '../edits/text/edit-text.ts'
import {
  editableText,
  EditText,
  RunUpdate,
  type RunId,
  type Literal,
  type ImportedRun,
  type RunWriter,
} from '../model/imported-run.ts'
import { replaceStreams } from './imported-runs.ts'
import { setTextBounds } from '../edits/text/set-text-bounds.ts'
import { setTextStyle } from '../edits/text/set-text-style.ts'
import { SetTextStyle } from '../model/text-style.ts'
import { setTextBox } from '../edits/text/set-text-box.ts'
import {
  BoxUpdate,
  sameStory,
  SetTextBounds,
  SetTextBox,
  textBoxes,
  type TextBox,
  type TextWriter,
} from '../model/text-box.ts'
import type { PageData } from './placed-images.ts'
import { insertImage } from '../edits/images/insert-image.ts'
import { setImageBounds } from '../edits/images/set-image-bounds.ts'
import {
  ImageChange,
  ImageMove,
  InsertImage,
  sameBounds,
  sameImage,
  SetImageBounds,
  visibleImages,
  type ImageWriter,
  type PlacedImage,
} from '../model/placed-image.ts'
import { setLayer } from '../edits/layers/set-layer.ts'
import { LayerUpdate, matches, SetLayer, updated, type Layer, type LayerWriter } from '../model/layers.ts'
import { checkLayerContent } from './content.ts'
import type { Groups } from './optional-content.ts'
import { setLinkTarget } from '../edits/links/set-link-target.ts'
import { Retarget, SetLinkTarget, type LinkWriter, type PageLink } from '../model/links.ts'
import { visibleLinks, type Annotation } from './page-links.ts'
import { setBookmarks } from '../edits/outline/set-bookmarks.ts'
import { restoreBookmarks } from '../edits/undo/restore-bookmarks.ts'
import {
  Outline,
  pageId,
  Replacement,
  same,
  SetBookmarks,
  type Bookmark,
  type OutlineWriter,
} from '../model/outline.ts'
import type { ObjectFile } from './objects.ts'
import { readOutline } from './outlines.ts'
import type { Sheet } from './page-tree.ts'
import { baseObjects, savePdf } from './save-pdf.ts'

type Writer = ImageWriter & RunWriter & TextWriter & LayerWriter & LinkWriter & OutlineWriter
interface Entry {
  readonly summary: PdfChange
  readonly inverse: Undo<Writer> | NavigationBatch
}
export interface PdfDraft {
  readonly editAt: (revision: number, edits: readonly PdfEdit[]) => number | Refusal
  readonly images: () => readonly PlacedImage[]
  readonly insertImage: (request: InsertImage) => number | Refusal
  readonly setImageBounds: (request: SetImageBounds) => number | Refusal
  readonly history: () => PdfHistory
  readonly historyStep: (request: HistoryStep) => number | Refusal
  readonly previewReplace: (request: ReplaceQuery) => ReplacePlan | Refusal
  readonly replaceText: (request: ReplacePlan) => number | Refusal
  readonly editableText: () => readonly ImportedRun[]
  readonly editableTextLimited: boolean
  readonly editText: (request: EditText) => number | Refusal
  readonly textBoxes: () => readonly TextBox[]
  readonly setTextBounds: (request: SetTextBounds) => number | Refusal
  readonly setTextStyle: (request: SetTextStyle) => number | Refusal
  readonly setTextBox: (request: SetTextBox) => number | Refusal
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

export function draft(
  file: ObjectFile,
  pages: readonly Sheet[],
  annotations: readonly Annotation[],
  groups: Groups,
  text: PageData,
  role: Role,
  context: Context,
): PdfDraft | Refusal {
  if (!atLeast(role, setBookmarks.role)) return refuse('not_allowed', 'Editing this PDF requires editor access')
  if (groups.size > 0) {
    const failure = checkLayerContent(pages, file.resolve)
    if (failure !== undefined) return failure
  }
  const data = readOutline(file, pages)
  if (isRefusal(data)) return data
  const source = baseObjects(file, data.objects, pages, text)
  if (isRefusal(source)) return source
  const { bodies, runs, limited } = source,
    changes = new Map<RunId, Literal>()
  const { targets, slots } = text,
    stories = new Map(text.stories),
    images = new Map(text.images)
  const initial = Outline.parse(
    data.entries.map(({ title, page, depth }) => ({ title, depth, target: targets[page - 1] })),
  )
  let outline = initial,
    revision = 0,
    latestReplacement: string | undefined
  const numbers = new Map(targets.map((id, i) => [id, i + 1]))
  const links = new Map(annotations.map(({ id, target }) => [id, pageId(pages[target - 1]?.id ?? '')]))
  let layers: readonly Layer[] = [...groups.values()]
  const state: Writer = {
    get layers() {
      return layers
    },
    changeLayer: (update) => {
      layers = updated(layers, update)
    },
    targets,
    links,
    slots,
    stories,
    runs,
    changes,
    limited,
    images,
    hasImages: (target) => [...images.values()].some((image) => image.target === target),
    changeImage: ({ image, after }) => {
      if (after) images.set(image.id, image)
      else images.delete(image.id)
    },
    moveImage: ({ id, after }) => {
      const image = images.get(id)
      if (image === undefined) throw new Error('Missing checked PDF placement')
      images.set(id, { ...image, box: after })
    },
    rewrite: ({ runId, after }) => {
      if (runs.get(runId)?.text === after) changes.delete(runId)
      else changes.set(runId, after)
    },
    changeBox: ({ id, after }) => {
      if (after === null) stories.delete(id)
      else stories.set(id, after)
    },
    get outline() {
      return outline
    },
    replace: (value) => {
      outline = value
    },
    repoint: (id, page) => {
      links.set(id, page)
    },
  }
  const bookmarks = () => outline.map(({ title, depth, target }) => ({ title, depth, page: numbers.get(target) ?? 0 }))
  const current = () =>
    annotations.map((item) => {
      const target = links.get(item.id),
        page = target === undefined ? undefined : numbers.get(target)
      return page === undefined || page === item.target ? item : { ...item, target: page }
    })
  const past: Entry[] = [],
    future: Entry[] = []
  let lastStep: HistoryStep | undefined
  function apply(ready: Prepared<Writer> | NavigationBatch, base: number, unchanged: boolean): number | Refusal {
    if (base <= revision && unchanged) return revision
    if (base !== revision) return refuse('changed_since', 'Read the current revision before editing')
    const change = ChangeId.safeParse('h_' + context.ids.next())
    if (!change.success) return refuse('invalid', 'Supply a valid change identity')
    const inverse = ready.run(state)
    if (isRefusal(inverse)) return inverse
    past.push({ summary: Object.freeze({ change: change.data, edit: ready.edit }), inverse })
    lastStep = undefined
    latestReplacement = undefined
    future.length = 0
    return ++revision
  }
  function applyText(ready: Prepared<Writer> | Refusal, base: number): number | Refusal {
    if (isRefusal(ready)) return ready
    const { before, after } = BoxUpdate.parse(ready.recorded)
    return apply(ready, base, sameStory(before, after))
  }
  function confirmation(step: Undo<Writer>) {
    const edit = [
      setLayer,
      setLinkTarget,
      restoreBookmarks,
      setTextBox,
      editText,
      replaceText,
      insertImage,
      setImageBounds,
    ].find((candidate) => candidate.name === step.edit)
    if (edit === undefined) return refuse('invalid', 'Unknown PDF history entry')
    return edit.confirm(state, step.recorded)
  }
  function travel(direction: HistoryStep['direction'], request?: HistoryStep): number | Refusal {
    if (request !== undefined && request.revision !== revision) {
      if (
        request.revision === lastStep?.revision &&
        direction === lastStep.direction &&
        request.change === lastStep.change
      )
        return revision
      return refuse('changed_since', 'Read the current history before stepping')
    }
    const redo = direction === 'redo',
      from = redo ? future : past,
      to = redo ? past : future
    const entry = from.at(-1)
    if (entry === undefined) return refuse('invalid', 'There is no such change')
    if (request !== undefined && request.change !== entry.summary.change)
      return refuse('changed_since', 'That change is not next in history')
    const prepared = 'run' in entry.inverse ? entry.inverse : confirmation(entry.inverse)
    if (isRefusal(prepared)) return prepared
    const inverse = prepared.run(state)
    if (isRefusal(inverse)) return inverse
    from.pop()
    to.push({ summary: entry.summary, inverse })
    lastStep = { revision, direction, change: entry.summary.change }
    latestReplacement = undefined
    return ++revision
  }
  return {
    editAt: (base, edits) => {
      const batch = navigationBatch(state, base, edits, context)
      return isRefusal(batch) ? batch : apply(batch, base, batch.unchanged)
    },
    images: () => visibleImages(state),
    insertImage: (request) => {
      const parsed = InsertImage.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose a placement ID, page, uploaded image, box and revision')
      const { revision: base, ...change } = parsed.data
      const ready = insertImage.prepare(state, change, context)
      if (isRefusal(ready)) return ready
      const { before, after } = ImageChange.parse(ready.recorded)
      return apply(ready, base, before === after)
    },
    setImageBounds: (request) => {
      const parsed = SetImageBounds.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose an image ID, new box and revision')
      const { revision: base, ...change } = parsed.data
      const ready = setImageBounds.prepare(state, change, context)
      if (isRefusal(ready)) return ready
      const { before, after } = ImageMove.parse(ready.recorded)
      return apply(ready, base, sameBounds(before, after))
    },
    history: () => ({ revision, undo: past.at(-1)?.summary ?? null, redo: future.at(-1)?.summary ?? null }),
    historyStep: (request) => {
      const parsed = HistoryStep.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose undo or redo with a change identity and revision')
      return travel(parsed.data.direction, parsed.data)
    },
    previewReplace: (request) => {
      const parsed = ReplaceQuery.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose a query, replacement and scope of next or all')
      const hits = selectHits(state, parsed.data)
      return isRefusal(hits) ? hits : { revision, scope: 'imported', ...parsed.data, hits }
    },
    replaceText: (request) => {
      const parsed = ReplacePlan.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Supply a reviewed imported text preview')
      const { revision: base, ...change } = parsed.data
      if (base !== revision) {
        if (base + 1 === revision && latestReplacement === JSON.stringify(parsed.data)) return revision
        return refuse('changed_since', 'Preview matches on the current revision')
      }
      const ready = replaceText.prepare(state, change, context)
      if (isRefusal(ready)) return ready
      const result = apply(
        ready,
        base,
        Batch.parse(ready.recorded).every((update) => update.before === update.after),
      )
      if (result === base + 1) latestReplacement = JSON.stringify(parsed.data)
      return result
    },
    editableText: () => editableText(state),
    editableTextLimited: limited,
    editText: (request) => {
      const parsed = EditText.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose a run, text range, replacement and revision')
      const { revision: base, ...change } = parsed.data
      const ready = editText.prepare(state, change, context)
      if (isRefusal(ready)) return ready
      const { before, after } = RunUpdate.parse(ready.recorded)
      return apply(ready, base, before === after)
    },
    textBoxes: () => textBoxes(state),
    setTextBounds: (request) => {
      const parsed = SetTextBounds.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose a box, fit rule, story ID and revision')
      const { revision: base, ...change } = parsed.data
      return applyText(setTextBounds.prepare(state, change, context), base)
    },
    setTextStyle: (request) => {
      const parsed = SetTextStyle.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose a text range, font, weight, RGB color and revision')
      const { revision: base, ...change } = parsed.data
      return applyText(setTextStyle.prepare(state, change, context), base)
    },
    setTextBox: (request) => {
      const parsed = SetTextBox.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose printable text, a box or ID and a revision')
      const { revision: base, ...change } = parsed.data
      return applyText(setTextBox.prepare(state, change, context), base)
    },
    layers: () => layers.map((item) => ({ ...item })),
    setLayer: (request) => {
      const parsed = SetLayer.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose a layer, visibility or position and a revision')
      const { revision: base, ...change } = parsed.data
      const ready = setLayer.prepare(state, change, context)
      if (isRefusal(ready)) return ready
      const { before, after } = LayerUpdate.parse(ready.recorded)
      return apply(
        ready,
        base,
        before.next === after.next && before.view === after.view && before.print === after.print,
      )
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
    undo: () => travel('undo'),
    redo: () => travel('redo'),
    save: () => {
      const changed = current().filter((item, index) => item !== annotations[index])
      const original = [...groups.values()].every((item, i) => {
        const layer = layers[i]
        return layer !== undefined && item.id === layer.id && matches(item, layer)
      })
      const unchanged =
        stories.size === text.stories.size &&
        [...stories].every(([id, story]) => sameStory(story, text.stories.get(id) ?? null))
      const samePictures =
        images.size === text.images.size &&
        [...images].every(([id, image]) => {
          const old = text.images.get(id)
          return old !== undefined && sameImage(old, image)
        })
      if (samePictures && unchanged && original && same(initial, outline) && changed.length === 0 && changes.size === 0)
        return file.bytes.slice()
      return savePdf(
        file,
        pages,
        replaceStreams(bodies, runs, changes),
        bookmarks(),
        changed,
        groups,
        layers,
        text,
        state,
      )
    },
  }
}
