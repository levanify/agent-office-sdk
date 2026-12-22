import { pageBoxes } from './edits/pages/page-boxes.ts'
import { combine, split, type FileInput } from './file/page-files.ts'
import { arrange, arrangementOf } from './file/page-changes.ts'
import { pageIndex } from './file/page-index.ts'
import { arrangementDraft } from './file/arrangement-draft.ts'
import { rotatePages } from './edits/pages/rotate-pages.ts'
import { deletePages } from './edits/pages/delete-pages.ts'
import { movePages } from './edits/pages/move-pages.ts'
import { restorePages } from './edits/undo/restore-pages.ts'
import type { ArrangementState, PageEntry, Transition } from './model/page-arrangement.ts'
export type { PageBoxes, RotatePages, MovePages, DeletePages, PageEntry } from './model/page-arrangement.ts'
export { pageBoxes, rotatePages, deletePages, movePages, restorePages }
import { setPdfLink } from './edits/links/set-pdf-link.ts'
import {
  changedRegions,
  visibleRegions,
  type PdfLink,
  type RegionState,
  type RegionEdit,
} from './model/link-regions.ts'
import { LinkId } from './model/links.ts'
import { writeRegions } from './file/region-objects.ts'
export type { PdfLink, SetPdfLink } from './model/link-regions.ts'
export { pdfSearch, searchAt, type SearchRequest } from './model/search-request.ts'
export type { InsertPage, PageState } from './model/page-insertion.ts'
import type { PageState, PageUpdate } from './model/page-insertion.ts'
import { insertPage } from './edits/pages/insert-page.ts'
import { insertedPages } from './file/inserted-pages.ts'
export type { PdfEdit } from './file/navigation-batch.ts'
import { defineType, isRefusal, type Context, type Role, type Refusal } from '@office/core'
import { setBookmarks, firstOutline } from './edits/collaboration/set-bookmarks.ts'
import { linkExample, setLinkTarget } from './edits/collaboration/set-link-target.ts'
import type { FontFace } from '@office/draw'
import { visibleImages, type InsertImage, type SetImageBounds, type PlacedImage } from './model/placed-image.ts'
import { readPictures } from './file/placed-images.ts'
import type { HistoryStep, PdfHistory, PdfChange } from './model/history.ts'
import type { ReplacePlan, ReplaceQuery } from './model/replacement.ts'
import type { EditText, ImportedRun } from './model/imported-run.ts'
import type { SetTextStyle } from './model/text-style.ts'
import { textBoxes, type TextBox, type SetTextBounds, type SetTextBox } from './model/text-box.ts'
import { readTextPages } from './file/text-boxes.ts'
import { SetLinkTarget, type PageLink, type Retarget, type LinkState } from './model/links.ts'
import { updated, type Layer, type LayerState, type LayerUpdate, type SetLayer } from './model/layers.ts'
import { setLayer } from './edits/layers/set-layer.ts'
import { readGroups } from './file/optional-content.ts'
import { directLinks, pageLinks, visibleLinks } from './file/page-links.ts'
import type { PdfDraft } from './file/pdf-draft.ts'
export type { ImageRotation, RotationState } from './model/image-turn.ts'
import { imageRotation } from './edits/images/image-rotation.ts'
export { imageRotation, insertPage, setBookmarks, setLinkTarget, setLayer, setPdfLink }
import { baseObjects, savePdf, writeObjects } from './file/save-pdf.ts'
import { checkLayerContent } from './file/content.ts'
import { rotations, type ImageTurn, type RotationState } from './model/image-turn.ts'
import { draft } from './file/draft.ts'
import { readOutline } from './file/outlines.ts'
import {
  pageId,
  destinations,
  SetBookmarks,
  type Bookmark,
  type OutlineState,
  type Replacement,
} from './model/outline.ts'
import { openObjects } from './file/objects.ts'
import { pageTree } from './file/page-tree.ts'
import { navigate, type Navigation, type Viewport } from './layout/navigation.ts'
import type { PageRequest, Thumbnail } from './model/page-request.ts'
export { pdfRender, pdfPageAt, pdfThumbnail } from './model/page-request.ts'
import { openManifest, pageManifest, type PdfDocument } from './model/pdf-document.ts'
export const pdfEngine = defineType<PdfDocument, PdfDocument>()({
  name: 'pdf',
  edits: [
    imageRotation,
    insertPage,
    setBookmarks,
    setLinkTarget,
    setPdfLink,
    setLayer,
    pageBoxes,
    rotatePages,
    movePages,
    deletePages,
  ],
  inverses: [restorePages],
  empty: () => {
    throw Error('Open an uploaded PDF')
  },
  open: openManifest,
  save: (reader) => pageManifest(reader.count),
  overlaps: (_, a, b) => a === b,
  settle: () => undefined,
  putResults: () => undefined,
})
export { pageManifest, type PdfDocument } from './model/pdf-document.ts'
import { renderPage, type Rendition } from './layout/render-page.ts'
import { previews } from './layout/thumbnails.ts'
import { search, type Match, type Search } from './read/search.ts'

export type {
  InsertImage,
  SetImageBounds,
  PlacedImage,
  HistoryStep,
  PdfHistory,
  PdfChange,
  ReplacePlan,
  ReplaceQuery,
  EditText,
  ImportedRun,
  SetTextBounds,
  SetTextStyle,
  TextBox,
  SetTextBox,
  Layer,
  SetLayer,
  PageLink,
  SetLinkTarget,
  Bookmark,
  SetBookmarks,
  PdfDraft,
  Match,
  Search,
  Navigation,
  PageRequest,
  Rendition,
  Thumbnail,
  Viewport,
}
export const pdf = Object.freeze({
  combine: (files: readonly FileInput[]) => combine(openPdf, files),
  split: (bytes: Uint8Array, partitions: readonly (readonly string[])[]) => split(openPdf, bytes, partitions),
  name: 'pdf',
  edits: Object.freeze([
    imageRotation,
    insertPage,
    setPdfLink,
    setLayer,
    pageBoxes,
    rotatePages,
    movePages,
    deletePages,
    Object.freeze({
      name: setBookmarks.name,
      role: setBookmarks.role,
      version: setBookmarks.version,
      says: setBookmarks.says,
      refuses: setBookmarks.refuses,
      input: SetBookmarks,
      example: firstOutline,
    }),
    Object.freeze({
      name: setLinkTarget.name,
      role: setLinkTarget.role,
      version: setLinkTarget.version,
      says: setLinkTarget.says,
      refuses: setLinkTarget.refuses,
      input: SetLinkTarget,
      example: linkExample,
    }),
  ]),
})

export interface IndexedPdfReader extends PdfReader {
  readonly pageIndex: (include?: { readonly media: boolean }) => readonly PageEntry[] | Refusal
}
export interface PdfReader {
  readonly images: () => readonly PlacedImage[]
  readonly textBoxes: () => readonly TextBox[]
  readonly layers: () => readonly Layer[]
  readonly links: () => readonly PageLink[]
  readonly pdfLinks: () => readonly PdfLink[]
  readonly namedDestinations: () => readonly { readonly name: string; readonly page: number }[]
  readonly bookmarks: () => readonly Bookmark[] | Refusal
  readonly edit: (role: Role, context: Context) => PdfDraft | Refusal
  readonly search: (request: Search) => readonly Match[] | Refusal
  readonly count: number
  readonly render: (request: PageRequest) => Rendition | Refusal
  readonly thumbnail: (request: Thumbnail) => Rendition | Refusal
  readonly navigate: (request: Navigation) => Viewport | Refusal
}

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
  const source = readPictures(file, pages, text)
  if (isRefusal(source)) return source
  const regions = pageLinks(pages, file)
  if (isRefusal(regions)) return regions
  const areas = visibleRegions(regions, source.targets)
  const links = directLinks(areas)
  const data = readOutline(file, pages)
  const raw = (role: Role, context: Context) => draft(file, pages, regions, groups, source, role, context, available)
  const reader: IndexedPdfReader = {
    pageIndex: (include) =>
      isRefusal(data) ? data : pageIndex(file, pages, data.entries, areas, reader.namedDestinations(), include),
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
    if (change.kind === 'region') {
      if (isRefusal(baseObjects(file, new Set(), pages, source))) return undefined
      const output = writeRegions(bytes, regions, changedRegions(regions, change.value))
      return isRefusal(output) ? undefined : output
    }
    const base = baseObjects(file, data.objects, pages, source)
    if (isRefusal(base)) return undefined
    let entries = data.entries
    let layers: readonly Layer[] = [...groups.values()]
    const images = new Map(source.images)
    const changed = []
    if (change.kind === 'layer') layers = updated(layers, change.value)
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
    raw,
    rearrange: (change: Transition) => {
      if (isRefusal(data)) return data
      const current = baseObjects(file, new Set(), pages, source)
      if (isRefusal(current)) return current
      return arrange(file, pages, current.bodies, change)
    },
    source,
    rewritten,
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
type Rewrite =
  | { readonly kind: 'layer'; readonly value: LayerUpdate }
  | { readonly kind: 'region'; readonly value: RegionEdit }
  | { readonly kind: 'outline'; readonly value: Replacement }
  | { readonly kind: 'link'; readonly value: Retarget }
  | { readonly kind: 'rotation'; readonly value: ImageTurn }
type Update = Rewrite | { readonly kind: 'insertion'; readonly value: PageUpdate }
export interface PdfSource
  extends ArrangementState, RotationState, PageState, OutlineState, LinkState, RegionState, LayerState {
  readonly reader: IndexedPdfReader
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
    arrangement: arrangementOf(
      () => current,
      open,
      (next) => {
        current = next
        cached = undefined
      },
    ),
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
