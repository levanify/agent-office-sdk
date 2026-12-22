import { replaceStreams } from './file/imported-runs.ts'
import { editableText, type RunState, type RunUpdate, type RunId, type Literal } from './model/imported-run.ts'
import { selectHits } from './model/replacement.ts'
export { pdfReplace, replacementAt } from './model/replacement.ts'
export * from './file/operations.ts'
import { readDrawings, writeDrawings } from './file/drawing-objects.ts'
import { updatedFigures, type DrawingState, type FigureEdit } from './model/page-drawing.ts'
import { annotations as drawingsOn } from './model/drawing-geometry.ts'
export type { Ink, Stamp } from './model/page-drawing.ts'
export type { PdfAnnotation } from './model/drawing-geometry.ts'
import { changedRegions, visibleRegions, type RegionState, type RegionEdit } from './model/link-regions.ts'
import { LinkId } from './model/links.ts'
import { writeRegions } from './file/region-objects.ts'
export type { PdfLink, SetPdfLink } from './model/link-regions.ts'
export { pdfSearch, searchAt, type SearchRequest } from './model/search-request.ts'
export type { InsertPage, PageState } from './model/page-insertion.ts'
import type { PageState, PageUpdate } from './model/page-insertion.ts'
import { insertedPages } from './file/inserted-pages.ts'
export type { PdfEdit } from './file/navigation-batch.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import type { FontFace } from '@office/draw'
import { visibleImages, pictureEdits, type PlacementUpdate, type PlacementState } from './model/placed-image.ts'
import { readPictures } from './file/placed-images.ts'
import { ReplaceQuery } from './model/replacement.ts'
import { textBoxes, type StoryState, type BoxUpdate } from './model/text-box.ts'
import { readTextPages } from './file/text-boxes.ts'
import { type Retarget, type LinkState } from './model/links.ts'
import { updated, type Layer, type LayerState, type LayerUpdate } from './model/layers.ts'
import { readGroups } from './file/optional-content.ts'
import { directLinks, pageLinks, visibleLinks } from './file/page-links.ts'
import type { PdfDraft } from './file/pdf-draft.ts'
export type { ImageRotation, RotationState } from './model/image-turn.ts'
import { baseObjects, savePdf, writeObjects } from './file/save-pdf.ts'
import { checkLayerContent } from './file/content.ts'
import { rotations, type ImageTurn, type RotationState } from './model/image-turn.ts'
import { draft } from './file/draft.ts'
import { readOutline } from './file/outlines.ts'
import { pageId, destinations, type OutlineState, type Replacement } from './model/outline.ts'
import { openObjects } from './file/objects.ts'
import { pageTree } from './file/page-tree.ts'
import { navigate, type Navigation, type Viewport } from './layout/navigation.ts'
import type { PageRequest, Thumbnail } from './model/page-request.ts'
export { pdfRender, pdfPageAt, pdfThumbnail } from './model/page-request.ts'
export { pageManifest, type PdfDocument } from './model/pdf-document.ts'
import { renderPage, type Rendition } from './layout/render-page.ts'
import { previews } from './layout/thumbnails.ts'
import { search, type Match, type Search } from './read/search.ts'
export type { ImageCrop, ImageOrder, InsertImage, SetImageBounds, PlacedImage } from './model/placed-image.ts'
export type { HistoryStep, PdfHistory, PdfChange } from './model/history.ts'
export type { ReplacePlan, ReplaceQuery } from './model/replacement.ts'
export type { EditText, ImportedRun } from './model/imported-run.ts'
export type { SetTextBounds, TextBox, SetTextBox } from './model/text-box.ts'
export type { SetTextStyle } from './model/text-style.ts'
export type { Layer, SetLayer } from './model/layers.ts'
export type { PageLink, SetLinkTarget } from './model/links.ts'
export type { SetBookmarks, Bookmark } from './model/outline.ts'
export type { PdfDraft, PdfReader, Match, Search, Navigation, PageRequest, Rendition, Thumbnail, Viewport }

import type { PdfReader } from './read/pdf-reader.ts'
import { visibleMarks, markedPage, type MarkupState, type MarkUpdate } from './model/markup.ts'
import { changedMarks, readMarkup, writeMarkup, glyphReader } from './file/markup-objects.ts'
export type { Highlight, LineMark, PdfMarkup } from './model/markup.ts'
function parsePdf(bytes: Uint8Array, face?: FontFace, bold?: FontFace) {
  const file = openObjects(bytes)
  if (isRefusal(file)) return file
  const groups = readGroups(file)
  if (isRefusal(groups)) return groups
  const tree = pageTree(file.root, file.resolve, groups)
  if (isRefusal(tree)) return tree
  const { pages, available } = tree
  const text = readTextPages(file, pages)
  if (isRefusal(text)) return text
  const pictures = readPictures(file, pages, text)
  if (isRefusal(pictures)) return pictures
  const savedDrawings = readDrawings(pages, file)
  if (isRefusal(savedDrawings)) return savedDrawings
  const boxes = new Map(pages.map((p) => [pageId(p.id), p]))
  const annotations = readMarkup(savedDrawings.remaining, file)
  if (isRefusal(annotations)) return annotations
  const source = {
    ...pictures,
    figures: savedDrawings.entries,
    marks: annotations.entries,
    glyphs: glyphReader(pages, file),
  }
  const regions = pageLinks(annotations.links, file)
  if (isRefusal(regions)) return regions
  const areas = visibleRegions(regions, source.targets)
  const links = directLinks(areas)
  const data = readOutline(file, pages)
  const collect = () => {
    if (isRefusal(data)) return data
    if (groups.size > 0) {
      const refusal = checkLayerContent(pages, file.resolve)
      if (refusal !== undefined) return refusal
    }
    const base = baseObjects(file, new Set(), pages, source)
    if (isRefusal(base)) return base
    return { ...base, changes: new Map<RunId, Literal>() }
  }
  let checked: ReturnType<typeof collect> | undefined
  const imported = () => (checked ??= collect())
  const reader: PdfReader = {
    annotations: () => drawingsOn(source.figures, source.targets, boxes),
    markup: () => visibleMarks(source.marks, source.targets),
    editableText: () => {
      const state = imported()
      return isRefusal(state)
        ? state
        : state.limited
          ? refuse('unsupported', 'This PDF exceeds the imported text discovery budget')
          : editableText(state)
    },
    previewReplace: (query) => {
      const state = imported()
      if (isRefusal(state)) return state
      const parsed = ReplaceQuery.safeParse(query)
      return parsed.success ? selectHits(state, parsed.data) : refuse('invalid', 'Choose a replacement query')
    },
    images: () => visibleImages(source),
    textBoxes: () => textBoxes(text),
    layers: () => Array.from(groups.values(), (layer) => ({ ...layer })),
    links: () => visibleLinks(links),
    pdfLinks: () =>
      areas.map((item) => ({ ...item, region: { ...item.region }, destination: { ...item.destination } })),
    namedDestinations: () =>
      Array.from(regions.names, ([name, target]) => ({ name, page: source.targets.indexOf(target) + 1 })),
    count: pages.length,
    bookmarks: () => (isRefusal(data) ? data : data.entries),
    edit: (role, context) => draft(file, pages, regions, groups, source, role, context, available),
    navigate: (request) => navigate(pages, request),
    thumbnail: previews(pages, file.resolve, source, face, bold),
    render: (request) => renderPage(pages, file.resolve, request, source, face, bold),
    search: (request) => search(pages, file.resolve, request, text.stories),
  }
  const outline = isRefusal(data) ? undefined : destinations(source.targets, data.entries)
  const targetIds = new Map(links.map(({ id, target }) => [id, pageId(pages[target - 1]?.id ?? '')]))
  const rewritten = (change: Rewrite) => {
    if (isRefusal(data) || (groups.size > 0 && checkLayerContent(pages, file.resolve) !== undefined)) return undefined
    if (change.kind === 'drawing') {
      if (isRefusal(baseObjects(file, new Set(), pages, source))) return undefined
      const saved = writeDrawings(bytes, pages, source.figures, updatedFigures(source.figures, change.value))
      return isRefusal(saved) ? undefined : saved
    }
    if (change.kind === 'markup') {
      if (isRefusal(baseObjects(file, new Set(), pages, source))) return undefined
      const next = changedMarks(source.marks, change.value, source.glyphs)
      if (next === undefined) return undefined
      const saved = writeMarkup(bytes, pages, source.marks, next)
      return isRefusal(saved) ? undefined : saved
    }
    if (change.kind === 'story' && markedPage(source.marks, change.value.id)) return undefined
    if (change.kind === 'runs') {
      const state = imported()
      if (isRefusal(state) || state.limited) return undefined
      if (
        change.value.some(({ runId }) => {
          const page = state.runs.get(runId)?.page
          const target = page === undefined ? undefined : source.targets[page - 1]
          return target === undefined || markedPage(source.marks, target)
        })
      )
        return undefined
      const changes = new Map(change.value.map(({ runId, after }) => [runId, after]))
      const output = writeObjects(file, replaceStreams(state.bodies, state.runs, changes))
      return isRefusal(output) ? undefined : output
    }
    if (change.kind === 'region') {
      if (isRefusal(baseObjects(file, new Set(), pages, source))) return undefined
      const output = writeRegions(bytes, regions, changedRegions(regions, change.value))
      return isRefusal(output) ? undefined : output
    }
    const base = baseObjects(file, data.objects, pages, source)
    if (isRefusal(base)) return undefined
    let entries = data.entries
    let layers: readonly Layer[] = [...groups.values()]
    const { images, apply } = pictureEdits(source.images),
      stories = new Map(source.stories)
    const changed = []
    if (change.kind === 'story') {
      const { id, after } = change.value
      if (after === null) stories.delete(id)
      else stories.set(id, after)
    } else if (change.kind === 'placement') apply(change.value)
    else if (change.kind === 'layer') layers = updated(layers, change.value)
    else if (change.kind === 'outline') {
      const lookup = new Map(source.targets.map((id, i) => [id, i + 1]))
      entries = change.value.after.map(({ title, depth, target }) => ({ title, depth, page: lookup.get(target) ?? 0 }))
    } else if (change.kind === 'link') {
      const original = links.find((item) => item.id === change.value.id)
      const target = source.targets.indexOf(change.value.after) + 1
      if (original === undefined || target === 0) return undefined
      changed.push({ ...original, target })
    } else {
      const access = rotations(images, source, (item) => images.set(item.id, item))
      if (!access.fits(change.value)) return undefined
      access.turn(change.value)
    }
    const saved = savePdf(file, pages, base.bodies, entries, changed, groups, layers, source, {
      ...source,
      images,
      stories,
    })
    return isRefusal(saved) ? undefined : saved
  }
  const inserted = (change: PageUpdate) => {
    if (isRefusal(data)) return undefined
    const current = baseObjects(file, new Set(), pages, source)
    if (isRefusal(current)) return undefined
    const update = insertedPages(file, pages, current.bodies, [change])
    if (isRefusal(update)) return undefined
    const saved = writeObjects(file, update.bodies)
    return isRefusal(saved) ? undefined : saved
  }
  return {
    reader,
    source,
    rewritten,
    imported,
    bytes,
    inserted,
    outline,
    targetIds,
    regions,
    boxes,
    nextLink: LinkId.parse('l_' + (file.count + 1) + 'g0R'),
    next: pageId(String(file.count + 1) + ' 0 R'),
  }
}

export function openPdf(bytes: Uint8Array, face?: FontFace, bold?: FontFace): PdfReader | Refusal {
  const result = parsePdf(bytes, face, bold)
  return isRefusal(result) ? result : result.reader
}

type Rewrite =
  | { readonly kind: 'drawing'; readonly value: FigureEdit }
  | { readonly kind: 'markup'; readonly value: MarkUpdate }
  | { readonly kind: 'runs'; readonly value: readonly RunUpdate[] }
  | { readonly kind: 'story'; readonly value: BoxUpdate }
  | { readonly kind: 'layer'; readonly value: LayerUpdate }
  | { readonly kind: 'region'; readonly value: RegionEdit }
  | { readonly kind: 'outline'; readonly value: Replacement }
  | { readonly kind: 'link'; readonly value: Retarget }
  | { readonly kind: 'placement'; readonly value: PlacementUpdate }
  | { readonly kind: 'rotation'; readonly value: ImageTurn }
type Update = Rewrite | { readonly kind: 'insertion'; readonly value: PageUpdate }
export interface PdfSource
  extends
    RotationState,
    PlacementState,
    MarkupState,
    DrawingState,
    PageState,
    OutlineState,
    LinkState,
    RegionState,
    LayerState,
    StoryState,
    RunState {
  readonly reader: PdfReader
  readonly checkpoint: () => () => void
  readonly copy: () => Uint8Array
}
export function openPdfSource(bytes: Uint8Array, face?: FontFace, bold?: FontFace): PdfSource | Refusal {
  const open = (raw: Uint8Array) => parsePdf(raw, face, bold)
  const first = open(bytes.slice())
  if (isRefusal(first)) return first
  let current = first
  let cached: { readonly turn: Update; readonly next: typeof current } | undefined
  const stage = (turn: Update) => {
    if (cached?.turn.value === turn.value) return cached.next
    const saved = turn.kind === 'insertion' ? current.inserted(turn.value) : current.rewritten(turn)
    if (saved === undefined) return undefined
    const next = open(saved)
    if (isRefusal(next) || next.outline === undefined) return undefined
    cached = { turn, next }
    return next
  }
  const apply = (update: Update) => {
    const next = stage(update)
    if (next === undefined) throw Error('Cannot replay a checked PDF update')
    current = next
    cached = undefined
  }
  return {
    get drawings() {
      return {
        entries: current.source.figures,
        pages: current.boxes,
        targets: current.source.targets,
        supports: (value: FigureEdit) => stage({ kind: 'drawing', value }) !== undefined,
        apply: (value: FigureEdit) => apply({ kind: 'drawing', value }),
      }
    },
    get marking() {
      return {
        entries: current.source.marks,
        targets: current.source.targets,
        glyphs: current.source.glyphs,
        supports: (value: MarkUpdate) => stage({ kind: 'markup', value }) !== undefined,
        apply: (value: MarkUpdate) => apply({ kind: 'markup', value }),
      }
    },
    get imported() {
      const state = current.imported()
      if (isRefusal(state) || state.limited) return undefined
      return {
        runs: state.runs,
        changes: state.changes,
        limited: state.limited,
        supportsRuns: (value: readonly RunUpdate[]) => stage({ kind: 'runs', value }) !== undefined,
        rewrite: (value: readonly RunUpdate[]) => apply({ kind: 'runs', value }),
      }
    },
    get placements() {
      return {
        ...current.source,
        supports: (value: PlacementUpdate) => stage({ kind: 'placement', value }) !== undefined,
        apply: (value: PlacementUpdate) => apply({ kind: 'placement', value }),
      }
    },
    get managed() {
      const { targets, slots, stories, images } = current.source
      return {
        targets,
        slots,
        stories,
        hasImages: (id: BoxUpdate['id']) => Array.from(images.values()).some((item) => item.target === id),
        supports: (value: BoxUpdate) => stage({ kind: 'story', value }) !== undefined,
        changeBox: (value: BoxUpdate) => apply({ kind: 'story', value }),
      }
    },
    get layerSettings() {
      return {
        layers: current.reader.layers(),
        supports: (value: LayerUpdate) => stage({ kind: 'layer', value }) !== undefined,
        apply: (value: LayerUpdate) => apply({ kind: 'layer', value }),
      }
    },
    get regions() {
      return {
        ...current.regions,
        targets: current.source.targets,
        bounds: (id: NonNullable<RegionEdit['after']>['page']) => current.boxes.get(id),
        next: current.nextLink,
        supports: (value: RegionEdit) => stage({ kind: 'region', value }) !== undefined,
        apply: (value: RegionEdit) => apply({ kind: 'region', value }),
      }
    },
    get destinations() {
      return {
        targets: current.source.targets,
        links: current.targetIds,
        supports: (value: Retarget) => stage({ kind: 'link', value }) !== undefined,
        apply: (value: Retarget) => apply({ kind: 'link', value }),
      }
    },
    get bookmarks() {
      return current.outline === undefined
        ? undefined
        : {
            targets: current.source.targets,
            outline: current.outline,
            supports: (value: Replacement) => stage({ kind: 'outline', value }) !== undefined,
            apply: (value: Replacement) => apply({ kind: 'outline', value }),
          }
    },
    pageOrder: {
      get next() {
        return current.next
      },
      get targets() {
        return current.source.targets
      },
      supports: (value: PageUpdate) => stage({ kind: 'insertion', value }) !== undefined,
      apply: (value: PageUpdate) => apply({ kind: 'insertion', value }),
    },
    get reader() {
      return current.reader
    },
    checkpoint: () => {
      const before = current
      return () => {
        current = before
        cached = undefined
      }
    },
    copy: () => current.bytes.slice(),
    rotations: {
      current: (id) => {
        const image = current.source.images.get(id)
        return image === undefined ? undefined : (image.angle ?? 0)
      },
      fits: (value) => stage({ kind: 'rotation', value }) !== undefined,
      turn: (value) => apply({ kind: 'rotation', value }),
    },
  }
}
