import { Result } from 'effect'
import { reviewDraft, reviewEdits, reviewCommands } from './review-draft.ts'
import type { Reviews, ReviewState } from '../model/annotation-review.ts'
import { drawingCommands, drawingDraft, drawingEdits } from './drawing-draft.ts'
import type { DrawingState, Figures } from '../model/page-drawing.ts'
import { highlight } from '../edits/markup/highlight.ts'
import { underline } from '../edits/markup/underline.ts'
import { strike } from '../edits/markup/strike.ts'
import type { Marks, MarkupState } from '../model/markup.ts'
import { markDraft, markCommands } from './markup-draft.ts'
import { imageCrop } from '../edits/images/image-crop.ts'
import { imageOrder } from '../edits/images/image-order.ts'
import { imageCommands } from './image-commands.ts'
import { regionDraft, regionCommand } from './region-draft.ts'
import { setPdfLink } from '../edits/links/set-pdf-link.ts'
import type { RegionState, RegionData } from '../model/link-regions.ts'
import { insertPage } from '../edits/pages/insert-page.ts'
import { InsertPage } from '../model/page-insertion.ts'
import { insertedPages, numberedRuns, type PlannedPages } from './inserted-pages.ts'
import type { Edition } from './pdf-draft.ts'
import { navigationBatch, type NavigationBatch } from './navigation-batch.ts'
import type { HistoryStep, PdfChange } from '../model/history.ts'
import { readAs, ChangeId, isRefusal, refuse, ownData } from '@office/core'
import type { Context, Refusal, Undo, Prepared } from '@office/core'
import { replaceText } from '../edits/text/replace-text.ts'
import { Batch, ReplacePlan, ReplaceQuery, selectHits } from '../model/replacement.ts'
import { editText } from '../edits/text/edit-text.ts'
import {
  editableText,
  EditText,
  RunUpdate,
  type RunId,
  type Literal,
  type RunState,
  type RunWriter,
} from '../model/imported-run.ts'
import { replaceStreams } from './imported-runs.ts'
import { storyCommands } from './story-commands.ts'
import { setTextBox } from '../edits/text/set-text-box.ts'
import { sameStory, textBoxes, type StoryState, type TextWriter } from '../model/text-box.ts'
import type { PageData } from './placed-images.ts'
import { imageRotation } from '../edits/images/image-rotation.ts'
import { rotations, type RotationState } from '../model/image-turn.ts'
import { insertImage } from '../edits/images/insert-image.ts'
import { setImageBounds } from '../edits/images/set-image-bounds.ts'
import {
  samePictures,
  visibleImages,
  type ImageReader,
  type PlacementState,
  pictureEdits,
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
const readRetarget = ownData(Retarget)
const readReplacement = ownData(Replacement)
const readLayerUpdate = ownData(LayerUpdate)
const readRunUpdate = ownData(RunUpdate)
const readBatch = ownData(Batch)
const ownOutline = ownData(Outline)

type Writer = { readonly pageOrder: PlannedPages } & RotationState &
  MarkupState &
  ReviewState &
  DrawingState &
  ImageReader &
  PlacementState &
  RunWriter &
  RunState &
  TextWriter & { readonly supports: NonNullable<NonNullable<StoryState['managed']>['supports']> } & StoryState &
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
  text: PageData & { readonly marks: Marks; readonly figures: Figures; readonly reviews: Reviews },
  context: Context,
  available: number,
): Edition | Refusal {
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
    { images, apply: changePlacement } = pictureEdits(text.images)
  const initial = ownOutline(
    data.entries.map(({ title, page, depth }) => ({ title, depth, target: targets[page - 1] })),
  )
  let outline = initial,
    revision = 0,
    latestRun: string | undefined,
    latestPage: string | undefined,
    latestLayer: string | undefined
  const numbers = () => new Map(pageOrder.targets.map((id, i) => [id, i + 1]))
  let layers: readonly Layer[] = [...groups.values()]
  const art = drawingDraft(text.figures, pages, () => pageOrder.targets)
  const marks = markDraft(text.marks, pages, file, () => pageOrder.targets, text.stories, stories, changes, runs)
  const review = reviewDraft(text.reviews, pages, marks.marking, art.drawings)
  const state: Writer = {
    review: review.review,
    marking: marks.marking,
    drawings: art.drawings,
    supportsRuns: marks.supportsRuns,
    get imported() {
      return state
    },
    get managed() {
      return state
    },
    supports: marks.supports,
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
    get placements() {
      return {
        images,
        slots,
        stories,
        targets: state.targets,
        apply: changePlacement,
      }
    },
    rewrite: (updates) => {
      for (const { runId, after } of updates) {
        if (runs.get(runId)?.text === after) changes.delete(runId)
        else changes.set(runId, after)
      }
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
  function apply(ready: Prepared<Writer> | NavigationBatch, base: number, unchanged: boolean): number | Refusal {
    if (base <= revision && unchanged) return revision
    if (base !== revision) return refuse('changed_since', 'Read the current revision before editing')
    const change = readAs(ChangeId, 'h_' + context.ids.next())
    if (Result.isFailure(change)) return refuse('invalid', 'Supply a valid change identity')
    const inverse = ready.run(state)
    if (isRefusal(inverse)) return inverse
    past.push({ summary: Object.freeze({ change: change.success, edit: ready.edit }), inverse })
    latestRun = undefined
    latestPage = undefined
    future.length = 0
    return ++revision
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
      imageCrop,
      imageOrder,
      ...reviewEdits,
      ...drawingEdits,
      highlight,
      underline,
      strike,
      imageRotation,
      insertImage,
      setImageBounds,
    ].find((candidate) => candidate.name === step.edit)
    if (edit === undefined) return refuse('invalid', 'Unknown PDF history entry')
    return edit.confirm(state, step.recorded)
  }
  function travel(direction: HistoryStep['direction']): number | Refusal {
    const redo = direction === 'redo',
      from = redo ? future : past,
      to = redo ? past : future
    const entry = from.at(-1)
    if (entry === undefined) return refuse('invalid', 'There is no such change')
    const prepared = 'run' in entry.inverse ? entry.inverse : confirmation(entry.inverse)
    if (isRefusal(prepared)) return prepared
    const inverse = prepared.run(state)
    if (isRefusal(inverse)) return inverse
    from.pop()
    to.push({ summary: entry.summary, inverse })
    latestRun = undefined
    latestPage = undefined
    return ++revision
  }
  return {
    advance: (value) => {
      revision = value
    },
    editAt: (base, edits) => {
      const batch = navigationBatch(state, base, edits, context, base + 1 === revision ? latestPage : undefined)
      if (isRefusal(batch)) return batch
      const result = apply(batch, base, batch.unchanged)
      if (result === base + 1 && !batch.unchanged) latestPage = batch.insertion
      return result
    },
    insertPage: (request) => {
      const parsed = readAs(InsertPage, request)
      if (Result.isFailure(parsed)) return refuse('invalid', 'Choose a page, size, rotation and revision')
      const { revision: base, ...change } = parsed.success
      if (base + 1 === revision && latestPage === JSON.stringify(parsed.success)) return revision
      const ready = insertPage.prepare(state, change, context)
      if (isRefusal(ready)) return ready
      const result = apply(ready, base, false)
      if (result === base + 1) latestPage = JSON.stringify(parsed.success)
      return result
    },
    images: () => visibleImages(state),
    ...reviewCommands(state, context, () => revision, apply),
    ...drawingCommands(state, context, () => revision, apply),
    ...markCommands(state, context, () => revision, apply),
    ...imageCommands(state, context, apply),
    history: () => ({ revision, undo: past.at(-1)?.summary ?? null, redo: future.at(-1)?.summary ?? null }),
    previewReplace: (request) => {
      const parsed = readAs(ReplaceQuery, request)
      if (Result.isFailure(parsed)) return refuse('invalid', 'Choose a query, replacement and scope of next or all')
      const hits = selectHits(state, parsed.success)
      return isRefusal(hits) ? hits : { revision, scope: 'imported', ...parsed.success, hits }
    },
    replaceText: (request) => {
      const parsed = readAs(ReplacePlan, request)
      if (Result.isFailure(parsed)) return refuse('invalid', 'Supply a reviewed imported text preview')
      const { revision: base } = parsed.success
      if (base !== revision) {
        if (base + 1 === revision && latestRun === JSON.stringify(parsed.success)) return revision
        return refuse('changed_since', 'Preview matches on the current revision')
      }
      const ready = replaceText.prepare(state, parsed.success, { ...context, baseRevision: revision })
      if (isRefusal(ready)) return ready
      const result = apply(
        ready,
        base,
        readBatch(ready.recorded).every((update) => update.before === update.after),
      )
      if (result === base + 1) latestRun = JSON.stringify(parsed.success)
      return result
    },
    editableText: () => editableText(state),
    editableTextLimited: limited,
    editText: (request) => {
      const parsed = readAs(EditText, request)
      if (Result.isFailure(parsed)) return refuse('invalid', 'Choose a run, text range, replacement and revision')
      const { revision: base } = parsed.success
      if (base + 1 === revision && latestRun === JSON.stringify(parsed.success)) return revision
      const ready = editText.prepare(state, parsed.success, { ...context, baseRevision: revision })
      if (isRefusal(ready)) return ready
      const { before, after } = readRunUpdate(ready.recorded)
      const result = apply(ready, base, before === after)
      if (result === base + 1) latestRun = JSON.stringify(parsed.success)
      return result
    },
    textBoxes: () => textBoxes(state),
    ...storyCommands(state, context, () => revision, apply),
    layers: () => layers.map((item) => ({ ...item })),
    setLayer: (request) => {
      const parsed = readAs(SetLayer, request)
      if (Result.isFailure(parsed)) return refuse('invalid', 'Choose a layer, visibility or position and a revision')
      const base = parsed.success.revision,
        key = JSON.stringify(parsed.success)
      if (base + 1 === revision && latestLayer === key) return revision
      const ready = setLayer.prepare(state, parsed.success, { ...context, baseRevision: revision })
      if (isRefusal(ready)) return ready
      const { before, after } = readLayerUpdate(ready.recorded)
      const same = before.next === after.next && before.view === after.view && before.print === after.print
      const result = apply(ready, base, same)
      if (result === base + 1) latestLayer = key
      return result
    },
    bookmarks,
    setBookmarks: (request) => {
      const parsed = readAs(SetBookmarks, request)
      if (Result.isFailure(parsed))
        return refuse('invalid', 'Choose valid bookmark titles, pages, depths and a revision')
      const ready = setBookmarks.prepare(state, parsed.success.entries, context)
      if (isRefusal(ready)) return ready
      const { after } = readReplacement(ready.recorded)
      return apply(ready, parsed.success.revision, same(after, outline))
    },
    links: links.pageLinks,
    pdfLinks: links.pdfLinks,
    setPdfLink: regionCommand(state, context, () => revision, apply),
    setLinkTarget: (request) => {
      const parsed = readAs(SetLinkTarget, request)
      if (Result.isFailure(parsed)) return refuse('invalid', 'Choose a link, page and revision')
      const { id, target, revision: base } = parsed.success
      const ready = setLinkTarget.prepare(state, { id, target }, context)
      if (isRefusal(ready)) return ready
      const { before, after } = readRetarget(ready.recorded)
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
      if (
        pageOrder.changes.length === 0 &&
        samePictures(images, text.images) &&
        unchanged &&
        original &&
        same(initial, outline) &&
        marks.unchanged() &&
        review.unchanged() &&
        art.unchanged() &&
        links.unchanged() &&
        changes.size === 0
      )
        return file.bytes.slice()
      const streams = replaceStreams(bodies, runs, changes)
      const ordered = insertedPages(file, pages, streams, pageOrder.changes, links.reserved())
      if (isRefusal(ordered)) return ordered
      const saved = savePdf(file, pages, ordered.bodies, bookmarks(), [], groups, layers, text, state, ordered.ordered)
      return review.save(art.save(marks.save(links.save(saved))))
    },
  }
}
