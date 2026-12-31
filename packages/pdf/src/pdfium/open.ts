import { Result } from 'effect'
import { readAs, refuse, type Refusal } from '@office/core'
import { navigate, type Navigation } from '../layout/navigation.ts'
import { Thumbnail, type PageRequest } from '../model/page-request.ts'
import { dimensions } from '../model/page-space.ts'
import { coordinates } from '../model/box-geometry.ts'
import type { PdfLink } from '../model/link-regions.ts'
import type { Bookmark } from '../model/outline.ts'
import type { FormField } from '../model/form-field.ts'
import { threads } from '../model/annotation-review.ts'
import { annotations as drawingsOn } from '../model/drawing-geometry.ts'
import { visibleMarks, type Mark, type VisibleGlyph } from '../model/markup.ts'
import { pageId } from '../model/outline.ts'
import type { PageEntry } from '../model/page-arrangement.ts'
import type { IndexedPdfReader } from '../read/pdf-reader.ts'
import type { Search } from '../read/search.ts'
import type { Pdfium } from './engine.ts'
import { letterRows } from '../model/letter-rows.ts'
import { readAnnotations, type Annotations } from './annotations.ts'
import type { PageContent } from '../model/page-content.ts'
import { readContent } from './page-content.ts'
import { readFields } from './forms.ts'
import { readBookmarks, readNames } from './navigation.ts'
import { pagePicture } from './page-picture.ts'
import { findText, readText, type PageText } from './page-text.ts'
import { readPages, type PdfPage } from './pages.ts'

const screenDensity = 2
const thumbnailDensity = 1

const notYet = () => refuse('unsupported', 'Send this change to the server that holds the PDF')

function kept<T>(make: () => T): () => T {
  let value: { readonly is: T } | undefined
  return () => (value ??= { is: make() }).is
}

function entriesOf(
  pages: readonly PdfPage[],
  bookmarks: readonly Bookmark[],
  links: readonly PdfLink[],
  fields: readonly FormField[],
) {
  const withFields = new Set(fields.flatMap(({ widgets }) => widgets.map(({ pageId }) => pageId)))
  return (include?: { readonly media: boolean }): readonly PageEntry[] => {
    const entries = pages.map((page, i) => {
      const marked: number[] = []
      const linked: string[] = []
      return {
        id: page.id,
        page: i + 1,
        angle: page.angle,
        ...(include?.media === true ? { media: coordinates(page.media) } : {}),
        crop: [page.left, page.bottom, page.right, page.top],
        unit: page.unit,
        bookmarks: marked,
        links: linked,
        destinations: [],
        fields: withFields.has(page.id) ? ('unsupported' as const) : ('none' as const),
      }
    })
    for (const [i, { page }] of bookmarks.entries()) entries[page - 1]?.bookmarks.push(i + 1)
    for (const { id, destination } of links)
      if (destination.kind !== 'web') entries[destination.page - 1]?.links.push(id)
    return entries
  }
}

export interface PdfiumFile {
  readonly bytes: Uint8Array
  readonly document: () => number
  readonly pages: readonly PdfPage[]
  readonly targets: readonly Mark['target'][]
  readonly reader: IndexedPdfReader
  readonly annotations: () => Annotations
  readonly names: () => ReadonlyMap<string, number>
  readonly outline: () => readonly Bookmark[]
  readonly content: (index: number) => PageContent | undefined
  readonly glyphs: (target: string) => readonly VisibleGlyph[] | undefined
}

export function readWithPdfium(pdfium: Pdfium, bytes: Uint8Array): PdfiumFile | Refusal {
  const handle = pdfium.document(bytes)
  if (handle === undefined)
    return pdfium.calls.FPDF_GetLastError() === 4
      ? refuse('unsupported', 'This PDF needs a password. Remove the password, then upload it again')
      : refuse('invalid', 'This file is damaged or is not a PDF')
  const document = (): number => {
    const again = pdfium.document(bytes)
    if (again === undefined) throw Error('A PDF that was open cannot be opened again')
    return again
  }
  const pages = readPages(pdfium, handle)
  if (pages.length === 0) return refuse('invalid', 'This PDF has no pages')
  const texts = new Map<number, PageText>()
  const textOf = (index: number): PageText => {
    const sheet = pages[index]
    if (sheet === undefined) return { text: '', glyphs: [] }
    const known = texts.get(index) ?? readText(pdfium, document(), index, sheet)
    texts.set(index, known)
    return known
  }
  const bookmarks = kept(() => readBookmarks(pdfium, document()))
  const annotations = kept(() => readAnnotations(pdfium, document(), pages))
  const links = () => annotations().links
  const names = kept(() => readNames(pdfium, document()))
  const fields = kept(() => readFields(pdfium, document(), pages, annotations().widgets))
  const contents = new Map<number, PageContent>()
  const targets = pages.map(({ id }) => pageId(id))
  const spaces = new Map(pages.map((page, i) => [targets[i] ?? pageId(page.id), page]))
  const reader = {
    count: pages.length,
    pageIndex: (include?: { readonly media: boolean }) => entriesOf(pages, bookmarks(), links(), fields())(include),
    render: (request: PageRequest) => pagePicture(pdfium, document(), pages, request, screenDensity),
    thumbnail: (request: Thumbnail) => {
      const parsed = readAs(Thumbnail, request)
      if (Result.isFailure(parsed))
        return refuse('invalid', 'Choose a page and a preview size between 1 and 512 pixels')
      const { page, size } = parsed.success
      const sheet = pages[page - 1]
      if (sheet === undefined) return refuse('invalid', `Choose a page from 1 to ${pages.length}`)
      const { width, height } = dimensions(sheet)
      const scale = Math.min(16, size / Math.max(width, height))
      return pagePicture(pdfium, document(), pages, { page, scale }, thumbnailDensity)
    },
    navigate: (request: Navigation) => navigate(pages, request),
    letters: (page: number) => {
      const { text, glyphs } = textOf(page - 1)
      return letterRows(
        text,
        glyphs.map((glyph) => glyph?.quad),
      )
    },
    search: (request: Search) => findText(pages, textOf, request),
    bookmarks,
    pdfLinks: links,
    links: () =>
      links().flatMap(({ id, page, region, destination }) =>
        destination.kind === 'web'
          ? []
          : [{ id, page, target: destination.page, rect: [region.left, region.bottom, region.right, region.top] }],
      ),
    namedDestinations: () => Array.from(names(), ([name, page]) => ({ name, page })),
    fields,
    reviews: () => {
      const { marks, figures, reviews } = annotations()
      return threads(marks, figures, reviews, targets)
    },
    annotations: () => drawingsOn(annotations().figures, targets, spaces),
    markup: () => visibleMarks(annotations().marks, targets),
    images: () => [],
    textBoxes: () => [],
    layers: () => [],
    editableText: notYet,
    previewReplace: notYet,
    edit: notYet,
    comment: notYet,
  } satisfies IndexedPdfReader
  return {
    bytes,
    document,
    pages,
    targets,
    reader,
    annotations,
    names,
    outline: bookmarks,
    content: (index) => {
      const sheet = pages[index]
      const known = contents.get(index)
      if (known !== undefined || sheet === undefined) return known
      const read = readContent(pdfium, document(), index, sheet)
      contents.set(index, read)
      return read
    },
    glyphs: (target) => {
      const index = targets.findIndex((id) => id === target)
      return index < 0 ? undefined : textOf(index).glyphs.filter((glyph) => glyph !== undefined)
    },
  }
}
