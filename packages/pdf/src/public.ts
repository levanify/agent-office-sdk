import { isRefusal, type Refusal } from '@office/core'
import { openObjects } from './file/objects.ts'
import { pageTree } from './file/page-tree.ts'
import { navigate, type Navigation, type Viewport } from './layout/navigation.ts'
import { renderPage, type PageRequest, type Rendition } from './layout/render-page.ts'
import { previews, type Thumbnail } from './layout/thumbnails.ts'
import { search, type Match, type Search } from './read/search.ts'

export type { Match, Search, Navigation, PageRequest, Rendition, Thumbnail, Viewport }
export interface PdfReader {
  readonly search: (request: Search) => readonly Match[] | Refusal
  readonly count: number
  readonly render: (request: PageRequest) => Rendition | Refusal
  readonly thumbnail: (request: Thumbnail) => Rendition | Refusal
  readonly navigate: (request: Navigation) => Viewport | Refusal
}

export function openPdf(bytes: Uint8Array): PdfReader | Refusal {
  const file = openObjects(bytes)
  if (isRefusal(file)) return file
  const pages = pageTree(file.root, file.resolve)
  if (isRefusal(pages)) return pages
  return {
    count: pages.length,
    navigate: (request) => navigate(pages, request),
    thumbnail: previews(pages, file.resolve),
    render: (request) => renderPage(pages, file.resolve, request),
    search: (request) => search(pages, file.resolve, request),
  }
}
