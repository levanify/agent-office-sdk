import type { PdfWriter, Rewrite, Update } from './model/pdf-writer.ts'
import type { IndexedPdfReader } from './read/pdf-reader.ts'
export type { IndexedPdfReader, PdfReader } from './read/pdf-reader.ts'
import { combine, split, type FileInput } from './file/page-files.ts'
import { arrange, arrangementOf } from './file/page-changes.ts'
import { pageIndex } from './file/page-index.ts'
import { arrangementDraft } from './file/arrangement-draft.ts'
import type { Transition } from './model/page-arrangement.ts'
export type { PageBoxes, RotatePages, MovePages, DeletePages, PageEntry } from './model/page-arrangement.ts'
import type { RunUpdate } from './model/imported-run.ts'
import { importedReading } from './file/imported-reading.ts'
export { pdfReplace, replacementAt } from './model/replacement.ts'
import { changedRegions, visibleRegions, type RegionEdit } from './model/link-regions.ts'
import { LinkId } from './model/links.ts'
import { writeRegions } from './file/region-objects.ts'
export type { PdfLink, SetPdfLink } from './model/link-regions.ts'
export { pdfSearch, searchAt, type SearchRequest } from './model/search-request.ts'
export type { InsertPage, PageState } from './model/page-insertion.ts'
import type { PageUpdate } from './model/page-insertion.ts'
import { insertedPages } from './file/inserted-pages.ts'
export type { PdfEdit } from './file/navigation-batch.ts'
import { isRefusal, type Context, type Role, type Refusal } from '@office/core'
import type { FontFace } from '@office/draw'
import { pictureEdits, type PlacementUpdate, visibleImages } from './model/placed-image.ts'
export type { ImageCrop, ImageOrder, InsertImage, SetImageBounds, PlacedImage } from './model/placed-image.ts'
import { readPictures } from './file/placed-images.ts'
export type { HistoryStep, PdfHistory, PdfChange } from './model/history.ts'
export type { ReplacePlan, ReplaceQuery } from './model/replacement.ts'
export type { EditText, ImportedRun } from './model/imported-run.ts'
export type { SetTextStyle } from './model/text-style.ts'
import { textBoxes, type BoxUpdate } from './model/text-box.ts'
export type { TextBox, SetTextBounds, SetTextBox } from './model/text-box.ts'
import { readTextPages } from './file/text-boxes.ts'
import { type Retarget } from './model/links.ts'
export type { SetLinkTarget, PageLink } from './model/links.ts'
import { updated, type Layer, type LayerUpdate } from './model/layers.ts'
export type { Layer, SetLayer } from './model/layers.ts'
import { readGroups } from './file/optional-content.ts'
import { directLinks, pageLinks, visibleLinks } from './file/page-links.ts'
export type { Bates } from './model/bates.ts'
export type { Watermark } from './model/watermark.ts'
export type { PdfDraft } from './file/pdf-draft.ts'
export type { ImageRotation, RotationState } from './model/image-turn.ts'
import { baseObjects, savePdf, writeObjects } from './file/save-pdf.ts'
import { checkLayerContent } from './file/content.ts'
import { rotations } from './model/image-turn.ts'
import { draft } from './file/draft.ts'
import { readOutline } from './file/outlines.ts'
import { pageId, destinations, type Replacement } from './model/outline.ts'
export type { SetBookmarks, Bookmark } from './model/outline.ts'
import { openRunning, runningPages, withRunning } from './file/running-content.ts'
import { runningOrder, runningDraft, furnitureOf } from './file/running-draft.ts'
export type { PageFurniture } from './model/page-furniture.ts'
import { pageTree } from './file/page-tree.ts'
import { navigate } from './layout/navigation.ts'
export type { Navigation, Viewport } from './layout/navigation.ts'
export type { PageRequest, Thumbnail } from './model/page-request.ts'
export { pdfRender, pdfPageAt, pdfThumbnail } from './model/page-request.ts'
import { pdfOperations } from './file/operations.ts'
export const pdf = Object.freeze({
  ...pdfOperations,
  combine: (files: readonly FileInput[]) => combine(openPdf, files),
  split: (bytes: Uint8Array, partitions: readonly (readonly string[])[]) => split(openPdf, bytes, partitions),
})
export {
  pdfEngine,
  highlight,
  strike,
  underline,
  pdfCommands,
  setTextBox,
  setTextStyle,
  setTextBounds,
  editText,
  replaceText,
  pageBoxes,
  pageFurniture,
  watermark,
  fill,
  bates,
  rotatePages,
  deletePages,
  movePages,
  restorePages,
  setPdfLink,
  insertPage,
  setBookmarks,
  setLinkTarget,
  setLayer,
  imageCrop,
  imageOrder,
  imageRotation,
  insertImage,
  setImageBounds,
} from './file/operations.ts'
export { pageManifest, type PdfDocument } from './model/pdf-document.ts'
import { renderPage } from './layout/render-page.ts'
export type { Rendition } from './layout/render-page.ts'
import { previews } from './layout/thumbnails.ts'
import { search } from './read/search.ts'
export type { Match, Search } from './read/search.ts'

import { visibleMarks, markedPage, type MarkUpdate } from './model/markup.ts'
import { changedMarks, readMarkup, writeMarkup, glyphReader } from './file/markup-objects.ts'
export type { Highlight, LineMark, PdfMarkup } from './model/markup.ts'
function parsePdf(bytes: Uint8Array, face?: FontFace, bold?: FontFace) {
  const opened = openRunning(bytes)
  if (isRefusal(opened)) return opened
  const { file, markings } = opened
  const groups = readGroups(file)
  if (isRefusal(groups)) return groups
  const tree = pageTree(file.root, file.resolve, groups)
  if (isRefusal(tree)) return tree
  const { available } = tree
  const pages = runningPages(tree.pages, markings)
  if (isRefusal(pages)) return pages
  const text = readTextPages(file, pages)
  if (isRefusal(text)) return text
  const pictures = readPictures(file, pages, text)
  if (isRefusal(pictures)) return pictures
  const annotations = readMarkup(pages, file)
  if (isRefusal(annotations)) return annotations
  const regions = pageLinks(annotations.links, file)
  if (isRefusal(regions)) return regions
  const glyphs = glyphReader(pages, file)
  const source = { ...pictures, marks: annotations.entries, glyphs, fields: regions.fields }
  const areas = visibleRegions(regions, source.targets)
  const links = directLinks(areas)
  const data = readOutline(file, pages)
  const { imported, inspect, rewriteRuns } = importedReading(
    file,
    pages,
    source,
    groups.size > 0,
    isRefusal(data) ? data : undefined,
  )
  const raw = (role: Role, context: Context) =>
    runningDraft(draft(file, pages, regions, groups, source, role, context, available), markings)
  const reader: IndexedPdfReader = {
    pageIndex: (include) =>
      isRefusal(data) ? data : pageIndex(file, pages, data.entries, areas, reader.namedDestinations(), include),
    ...inspect,
    fields: () => regions.fields,
    markup: () => visibleMarks(source.marks, source.targets),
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
    edit: (role, context) =>
      arrangementDraft(
        raw(role, context),
        context,
        (bytes) => openPdfSource(bytes, face, bold),
        (bytes) => {
          const parsed = parsePdf(bytes, face, bold)
          return isRefusal(parsed) ? parsed : parsed.raw(role, context)
        },
      ),
    navigate: (request) => navigate(pages, request),
    thumbnail: previews(pages, file.resolve, source, face, bold),
    render: (request) => renderPage(pages, file.resolve, request, source, face, bold),
    search: (request) => search(pages, file.resolve, request, text.stories),
  }
  const outline = isRefusal(data) ? undefined : destinations(source.targets, data.entries)
  const targetIds = new Map(links.map(({ id, target }) => [id, pageId(pages[target - 1]?.id ?? '')]))
  const rewritten = (change: Rewrite) => {
    if (isRefusal(data) || (groups.size > 0 && checkLayerContent(pages, file.resolve) !== undefined)) return undefined
    if (change.kind === 'markup') {
      if (isRefusal(baseObjects(file, new Set(), pages, source))) return undefined
      const next = changedMarks(source.marks, change.value, source.glyphs)
      if (next === undefined) return undefined
      const saved = writeMarkup(file.bytes, pages, source.marks, next)
      return isRefusal(saved) ? undefined : saved
    }
    if (change.kind === 'story' && markedPage(source.marks, change.value.id)) return undefined
    if (change.kind === 'runs') return rewriteRuns(change.value)
    if (change.kind === 'region') {
      if (isRefusal(baseObjects(file, new Set(), pages, source))) return undefined
      const output = writeRegions(file.bytes, regions, changedRegions(regions, change.value))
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
    bare: file.bytes,
    markings,
    raw,
    rearrange: (change: Transition) => {
      if (isRefusal(data)) return data
      const current = baseObjects(file, new Set(), pages, source)
      if (isRefusal(current)) return current
      return runningOrder(arrange(file, pages, current.bodies, change), markings)
    },
    source,
    rewritten,
    imported,
    bytes,
    inserted,
    outline,
    targetIds,
    regions,
    boxes: new Map(pages.map((p) => [pageId(p.id), p])),
    nextLink: LinkId.parse('l_' + (file.count + 1) + 'g0R'),
    next: pageId(String(file.count + 1) + ' 0 R'),
  }
}

export function openPdf(bytes: Uint8Array, face?: FontFace, bold?: FontFace): IndexedPdfReader | Refusal {
  const result = parsePdf(bytes, face, bold)
  return isRefusal(result) ? result : result.reader
}

export interface PdfSource extends PdfWriter {
  readonly reader: IndexedPdfReader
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
    const decorated = withRunning(saved, current.markings)
    if (isRefusal(decorated)) return undefined
    const next = open(decorated)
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
  const source = () => current
  const replace = (next: typeof current) => {
    current = next
    cached = undefined
  }
  return {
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
    arrangement: arrangementOf(source, open, replace),
    furniture: furnitureOf(source, open, replace),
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
