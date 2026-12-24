import { refuse, type Refusal } from '@office/core'
import { navigate } from '../layout/navigation.ts'
import { Thumbnail } from '../model/page-request.ts'
import { dimensions } from '../model/page-space.ts'
import { coordinates } from '../model/box-geometry.ts'
import type { PdfLink } from '../model/link-regions.ts'
import type { Bookmark } from '../model/outline.ts'
import type { PageEntry } from '../model/page-arrangement.ts'
import type { IndexedPdfReader } from '../read/pdf-reader.ts'
import type { Pdfium } from './engine.ts'
import { readBookmarks, readLinks } from './navigation.ts'
import { pagePicture } from './page-picture.ts'
import { findText, readText, type PageText } from './page-text.ts'
import { readPages, type PdfPage } from './pages.ts'

const screenDensity = 2
const thumbnailDensity = 1

const notYet = () => refuse('unsupported', 'This PDF can be read and searched. Editing it is not supported yet')

function kept<T>(make: () => T): () => T {
  let value: { readonly is: T } | undefined
  return () => (value ??= { is: make() }).is
}

function entriesOf(pages: readonly PdfPage[], bookmarks: readonly Bookmark[], links: readonly PdfLink[]) {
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
        fields: 'none' as const,
      }
    })
    for (const [i, { page }] of bookmarks.entries()) entries[page - 1]?.bookmarks.push(i + 1)
    for (const { id, destination } of links)
      if (destination.kind !== 'web') entries[destination.page - 1]?.links.push(id)
    return entries
  }
}

export function readWithPdfium(pdfium: Pdfium, bytes: Uint8Array): IndexedPdfReader | Refusal {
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
    const known = texts.get(index) ?? readText(pdfium, document(), index)
    texts.set(index, known)
    return known
  }
  const bookmarks = kept(() => readBookmarks(pdfium, document()))
  const links = kept(() => pages.flatMap((_, index) => readLinks(pdfium, document(), index)))
  return {
    count: pages.length,
    pageIndex: (include) => entriesOf(pages, bookmarks(), links())(include),
    render: (request) => pagePicture(pdfium, document(), pages, request, screenDensity),
    thumbnail: (request) => {
      const parsed = Thumbnail.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose a page and a preview size between 1 and 512 pixels')
      const { page, size } = parsed.data
      const sheet = pages[page - 1]
      if (sheet === undefined) return refuse('invalid', `Choose a page from 1 to ${pages.length}`)
      const { width, height } = dimensions(sheet)
      const scale = Math.min(16, size / Math.max(width, height))
      return pagePicture(pdfium, document(), pages, { page, scale }, thumbnailDensity)
    },
    navigate: (request) => navigate(pages, request),
    search: (request) => findText(pages, textOf, request),
    bookmarks,
    pdfLinks: links,
    links: () =>
      links().flatMap(({ id, page, region, destination }) =>
        destination.kind === 'web'
          ? []
          : [{ id, page, target: destination.page, rect: [region.left, region.bottom, region.right, region.top] }],
      ),
    namedDestinations: () => [],
    fields: () => [],
    reviews: () => [],
    annotations: () => [],
    markup: () => [],
    images: () => [],
    textBoxes: () => [],
    layers: () => [],
    editableText: notYet,
    previewReplace: notYet,
    edit: notYet,
    comment: notYet,
  }
}
