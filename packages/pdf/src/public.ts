import { isRefusal, type Context, type Role, type Refusal } from '@office/core'
import { draft, type PdfDraft } from './file/draft.ts'
import { readOutline } from './file/outlines.ts'
import type { Bookmark, SetBookmarks } from './model/outline.ts'
import { openObjects } from './file/objects.ts'
import { pageTree } from './file/page-tree.ts'
import { navigate, type Navigation, type Viewport } from './layout/navigation.ts'
import { renderPage, type PageRequest, type Rendition } from './layout/render-page.ts'
import { previews, type Thumbnail } from './layout/thumbnails.ts'
import { search, type Match, type Search } from './read/search.ts'

export type { Bookmark, SetBookmarks, PdfDraft, Match, Search, Navigation, PageRequest, Rendition, Thumbnail, Viewport }
export interface PdfReader {
  readonly bookmarks: () => readonly Bookmark[] | Refusal
  readonly edit: (role: Role, context: Context) => PdfDraft | Refusal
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
    bookmarks: () => {
      const data = readOutline(file, pages)
      return isRefusal(data) ? data : data.entries
    },
    edit: (role, context) => draft(file, pages, role, context),
    navigate: (request) => navigate(pages, request),
    thumbnail: previews(pages, file.resolve),
    render: (request) => renderPage(pages, file.resolve, request),
    search: (request) => search(pages, file.resolve, request),
  }
}
