export { pdfSearch, searchAt, type SearchRequest } from './model/search-request.ts'
export type { InsertPage, PageState } from './model/page-insertion.ts'
import type { PageState, PageUpdate } from './model/page-insertion.ts'
import { insertPage } from './edits/pages/insert-page.ts'
import { insertedPages } from './file/inserted-pages.ts'
export type { PdfEdit } from './file/navigation-batch.ts'
import { defineType, isRefusal, type Context, type Role, type Refusal } from '@office/core'
import { setBookmarks, firstOutline } from './edits/collaboration/set-bookmarks.ts'
export { setBookmarks }
import { firstPage, setLinkTarget } from './edits/links/set-link-target.ts'
import type { FontFace } from '@office/draw'
import { visibleImages, type InsertImage, type SetImageBounds, type PlacedImage } from './model/placed-image.ts'
import { readPictures } from './file/placed-images.ts'
import type { HistoryStep, PdfHistory, PdfChange } from './model/history.ts'
import type { ReplacePlan, ReplaceQuery } from './model/replacement.ts'
import type { EditText, ImportedRun } from './model/imported-run.ts'
import type { SetTextStyle } from './model/text-style.ts'
import { textBoxes, type TextBox, type SetTextBounds, type SetTextBox } from './model/text-box.ts'
import { readTextPages } from './file/text-boxes.ts'
import { SetLinkTarget, type PageLink } from './model/links.ts'
import type { Layer, SetLayer } from './model/layers.ts'
import { readGroups } from './file/optional-content.ts'
import { pageLinks, visibleLinks } from './file/page-links.ts'
import type { PdfDraft } from './file/pdf-draft.ts'
export type { ImageRotation, RotationState } from './model/image-turn.ts'
import { imageRotation } from './edits/images/image-rotation.ts'
export { imageRotation, insertPage }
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
  edits: [imageRotation, insertPage, setBookmarks],
  inverses: [],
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
  name: 'pdf',
  edits: Object.freeze([
    imageRotation,
    insertPage,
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
      example: Object.freeze({ revision: 0, ...firstPage }),
    }),
  ]),
})

export interface PdfReader {
  readonly images: () => readonly PlacedImage[]
  readonly textBoxes: () => readonly TextBox[]
  readonly layers: () => readonly Layer[]
  readonly links: () => readonly PageLink[]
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
  const links = pageLinks(pages, file.resolve)
  if (isRefusal(links)) return links
  const data = readOutline(file, pages)
  const reader: PdfReader = {
    images: () => visibleImages(source),
    textBoxes: () => textBoxes(text),
    layers: () => Array.from(groups.values(), (layer) => ({ ...layer })),
    links: () => visibleLinks(links),
    count: pages.length,
    bookmarks: () => (isRefusal(data) ? data : data.entries),
    edit: (role, context) => draft(file, pages, links, groups, source, role, context, available),
    navigate: (request) => navigate(pages, request),
    thumbnail: previews(pages, file.resolve, source, face, bold),
    render: (request) => renderPage(pages, file.resolve, request, source, face, bold),
    search: (request) => search(pages, file.resolve, request, text.stories),
  }
  const outline = isRefusal(data) ? undefined : destinations(source.targets, data.entries)
  const outlined = (change: Replacement) => {
    if (isRefusal(data) || (groups.size > 0 && checkLayerContent(pages, file.resolve) !== undefined)) return undefined
    const base = baseObjects(file, data.objects, pages, source)
    if (isRefusal(base)) return undefined
    const lookup = new Map(source.targets.map((id, i) => [id, i + 1]))
    const entries = change.after.map(({ title, depth, target }) => ({ title, depth, page: lookup.get(target) ?? 0 }))
    const saved = savePdf(file, pages, base.bodies, entries, [], groups, [...groups.values()], source, source)
    return isRefusal(saved) ? undefined : saved
  }
  const turned = (turn: ImageTurn): Uint8Array | undefined => {
    const images = new Map(source.images),
      access = rotations(images, source, (item) => images.set(item.id, item))
    if (!access.fits(turn)) return undefined
    if (groups.size > 0 && checkLayerContent(pages, file.resolve) !== undefined) return undefined
    if (isRefusal(data)) return undefined
    const base = baseObjects(file, data.objects, pages, source)
    if (isRefusal(base)) return undefined
    access.turn(turn)
    const saved = savePdf(file, pages, base.bodies, data.entries, [], groups, [...groups.values()], source, {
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
  return { reader, source, turned, bytes, inserted, outline, outlined, next: pageId(String(file.count + 1) + ' 0 R') }
}

export function openPdf(bytes: Uint8Array, face?: FontFace, bold?: FontFace): PdfReader | Refusal {
  const result = parsePdf(bytes, face, bold)
  return isRefusal(result) ? result : result.reader
}

type Update = ImageTurn | PageUpdate | Replacement
export interface PdfSource extends RotationState, PageState, OutlineState {
  readonly reader: PdfReader
  readonly copy: () => Uint8Array
}
export function openPdfSource(bytes: Uint8Array, face?: FontFace, bold?: FontFace): PdfSource | Refusal {
  const open = (raw: Uint8Array) => parsePdf(raw, face, bold)
  const first = open(bytes.slice())
  if (isRefusal(first)) return first
  let current = first
  let cached: { readonly turn: Update; readonly next: typeof current } | undefined
  const stage = (turn: Update) => {
    if (cached?.turn === turn) return cached.next
    const saved =
      'append' in turn ? current.inserted(turn) : 'id' in turn ? current.turned(turn) : current.outlined(turn)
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
    get bookmarks() {
      return current.outline === undefined
        ? undefined
        : {
            targets: current.source.targets,
            outline: current.outline,
            supports: (change: Replacement) => stage(change) !== undefined,
            apply,
          }
    },
    pageOrder: {
      get next() {
        return current.next
      },
      get targets() {
        return current.source.targets
      },
      supports: (change) => stage(change) !== undefined,
      apply,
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
      fits: (turn) => stage(turn) !== undefined,
      turn: apply,
    },
  }
}
