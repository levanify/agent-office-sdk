import { regionDraft, regionCommand } from './region-draft.ts'
import { setPdfLink } from '../edits/links/set-pdf-link.ts'
import type { RegionState, RegionData } from '../model/link-regions.ts'
import { insertPage } from '../edits/pages/insert-page.ts'
import { InsertPage } from '../model/page-insertion.ts'
import { insertedPages, numberedRuns, type PlannedPages } from './inserted-pages.ts'
import type { PdfDraft } from './pdf-draft.ts'
import { navigationBatch, type NavigationBatch } from './navigation-batch.ts'
import { atLeast, ChangeId, isRefusal, refuse } from '@office/core'
import type { Context, Refusal, Role, Undo, Prepared } from '@office/core'
import { HistoryStep, type PdfChange } from '../model/history.ts'
import { replaceText } from '../edits/text/replace-text.ts'
import { Batch, ReplacePlan, ReplaceQuery, selectHits } from '../model/replacement.ts'
import { editText } from '../edits/text/edit-text.ts'
import { editableText, EditText, RunUpdate, type RunId, type Literal, type RunWriter } from '../model/imported-run.ts'
import { replaceStreams } from './imported-runs.ts'
import { setTextBounds } from '../edits/text/set-text-bounds.ts'
import { setTextStyle } from '../edits/text/set-text-style.ts'
import { SetTextStyle } from '../model/text-style.ts'
import { setTextBox } from '../edits/text/set-text-box.ts'
import { BoxUpdate, sameStory, SetTextBounds, SetTextBox, textBoxes, type TextWriter } from '../model/text-box.ts'
import type { PageData } from './placed-images.ts'
import { imageRotation } from '../edits/images/image-rotation.ts'
import { ImageRotation, ImageTurn, rotations, type RotationState } from '../model/image-turn.ts'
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
} from '../model/placed-image.ts'
import { setLayer } from '../edits/layers/set-layer.ts'
import { LayerUpdate, matches, SetLayer, updated, type Layer, type LayerState } from '../model/layers.ts'
import { checkLayerContent } from './content.ts'
import type { Groups } from './optional-content.ts'
import { setLinkTarget } from '../edits/links/set-link-target.ts'
import { Retarget, SetLinkTarget, type LinkWriter } from '../model/links.ts'
import { setBookmarks } from '../edits/outline/set-bookmarks.ts'
import { restoreBookmarks } from '../edits/undo/restore-bookmarks.ts'
import { Outline, Replacement, same, SetBookmarks, type OutlineWriter } from '../model/outline.ts'
import type { ObjectFile } from './objects.ts'
import { readOutline } from './outlines.ts'
import type { Sheet } from './page-tree.ts'
import { baseObjects, savePdf } from './save-pdf.ts'

type Writer = { readonly pageOrder: PlannedPages } & RotationState &
  ImageWriter &
  RunWriter &
  TextWriter &
  LayerState &
  RegionState &
  LinkWriter &
  OutlineWriter
interface Entry {
  readonly summary: PdfChange
  readonly inverse: Undo<Writer> | NavigationBatch
}
export function draft(
  file: ObjectFile,
  pages: readonly Sheet[],
  annotations: RegionData,
  groups: Groups,
  text: PageData,
  role: Role,
  context: Context,
  available: number,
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
  const links = regionDraft(annotations, file, pages, bodies, available),
    pageOrder = links.order,
    { targets, slots } = text,
    stories = new Map(text.stories),
    images = new Map(text.images)
  const initial = Outline.parse(
    data.entries.map(({ title, page, depth }) => ({ title, depth, target: targets[page - 1] })),
  )
  let outline = initial,
    revision = 0,
    latestReplacement: string | undefined,
    latestPage: string | undefined,
    latestLayer: string | undefined
  const numbers = () => new Map(pageOrder.targets.map((id, i) => [id, i + 1]))
  let layers: readonly Layer[] = [...groups.values()]
  const state: Writer = {
    layerSettings: {
      get layers() {
        return layers
      },
      apply: (update) => {
        layers = updated(layers, update)
      },
    },
    pageOrder,
    get targets() {
      return pageOrder.targets
    },
    regions: links.regions,
    get links() {
      return links.links()
    },
    slots,
    stories,
    get runs() {
      return numberedRuns(runs, targets, pageOrder)
    },
    changes,
    limited,
    images,
    rotations: rotations(images, text, (item) => images.set(item.id, item)),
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
    repoint: links.repoint,
  }
  const bookmarks = () => {
    const lookup = numbers()
    return outline.map(({ title, depth, target }) => ({ title, depth, page: lookup.get(target) ?? 0 }))
  }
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
    latestPage = undefined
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
      setPdfLink,
      restoreBookmarks,
      setTextBox,
      editText,
      replaceText,
      insertPage,
      imageRotation,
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
    latestPage = undefined
    return ++revision
  }
  return {
    editAt: (base, edits) => {
      const batch = navigationBatch(state, base, edits, context, base + 1 === revision ? latestPage : undefined)
      if (isRefusal(batch)) return batch
      const result = apply(batch, base, batch.unchanged)
      if (result === base + 1 && !batch.unchanged) latestPage = batch.insertion
      return result
    },
    insertPage: (request) => {
      const parsed = InsertPage.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose a page, size, rotation and revision')
      const { revision: base, ...change } = parsed.data
      if (base + 1 === revision && latestPage === JSON.stringify(parsed.data)) return revision
      const ready = insertPage.prepare(state, change, context)
      if (isRefusal(ready)) return ready
      const result = apply(ready, base, false)
      if (result === base + 1) latestPage = JSON.stringify(parsed.data)
      return result
    },
    images: () => visibleImages(state),
    imageRotation: (request) => {
      const parsed = ImageRotation.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose an image, angle, center and revision')
      const { revision: base, ...change } = parsed.data
      const ready = imageRotation.prepare(state, change, context)
      if (isRefusal(ready)) return ready
      const { before, after } = ImageTurn.parse(ready.recorded)
      return apply(ready, base, before === after)
    },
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
      const base = parsed.data.revision,
        key = JSON.stringify(parsed.data)
      if (base + 1 === revision && latestLayer === key) return revision
      const ready = setLayer.prepare(state, parsed.data, { ...context, baseRevision: revision })
      if (isRefusal(ready)) return ready
      const { before, after } = LayerUpdate.parse(ready.recorded)
      const same = before.next === after.next && before.view === after.view && before.print === after.print
      const result = apply(ready, base, same)
      if (result === base + 1) latestLayer = key
      return result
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
    links: links.pageLinks,
    pdfLinks: links.pdfLinks,
    setPdfLink: regionCommand(state, context, () => revision, apply),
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
      if (
        pageOrder.changes.length === 0 &&
        samePictures &&
        unchanged &&
        original &&
        same(initial, outline) &&
        links.unchanged() &&
        changes.size === 0
      )
        return file.bytes.slice()
      const streams = replaceStreams(bodies, runs, changes)
      const ordered = insertedPages(file, pages, streams, pageOrder.changes, links.reserved())
      if (isRefusal(ordered)) return ordered
      return links.save(
        savePdf(file, pages, ordered.bodies, bookmarks(), [], groups, layers, text, state, ordered.ordered),
      )
    },
  }
}
