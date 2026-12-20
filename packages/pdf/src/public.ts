import { isRefusal, type Context, type Role, type Refusal } from '@office/core'
import { setBookmarks } from './edits/outline/set-bookmarks.ts'
import { setLinkTarget } from './edits/links/set-link-target.ts'
import { Destination, SetLinkTarget, type PageLink } from './model/links.ts'
import { pageLinks, visibleLinks } from './file/page-links.ts'
import { draft, type PdfDraft } from './file/draft.ts'
import { readOutline } from './file/outlines.ts'
import { SetBookmarks, type Bookmark } from './model/outline.ts'
import { openObjects } from './file/objects.ts'
import { pageTree } from './file/page-tree.ts'
import { navigate, type Navigation, type Viewport } from './layout/navigation.ts'
import { renderPage, type PageRequest, type Rendition } from './layout/render-page.ts'
import { previews, type Thumbnail } from './layout/thumbnails.ts'
import { search, type Match, type Search } from './read/search.ts'

export type { PageLink, SetLinkTarget, Bookmark, SetBookmarks, PdfDraft, Match, Search, Navigation, PageRequest, Rendition, Thumbnail, Viewport }
function descriptor<Name extends string>({ name, version, role, says, refuses }: {
  readonly name: Name
  readonly version: number
  readonly role: Role
  readonly says: string
  readonly refuses: readonly string[]
}) {
  return { name, version, role, says, refuses }
}

export const pdf = Object.freeze({
  name: 'pdf',
  edits: Object.freeze([
    Object.freeze({ ...descriptor(setBookmarks), input: SetBookmarks, example: SetBookmarks.parse({ revision: 0, entries: setBookmarks.example }) }),
    Object.freeze({ ...descriptor(setLinkTarget), input: SetLinkTarget, example: SetLinkTarget.parse({ revision: 0, ...Destination.parse(setLinkTarget.example) }) }),
  ]),
})

export interface PdfReader {
  readonly links: () => readonly PageLink[]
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
  const links = pageLinks(pages, file.resolve)
  if (isRefusal(links)) return links
  return {
    links: () => visibleLinks(links),
    count: pages.length,
    bookmarks: () => {
      const data = readOutline(file, pages)
      return isRefusal(data) ? data : data.entries
    },
    edit: (role, context) => draft(file, pages, links, role, context),
    navigate: (request) => navigate(pages, request),
    thumbnail: previews(pages, file.resolve),
    render: (request) => renderPage(pages, file.resolve, request),
    search: (request) => search(pages, file.resolve, request),
  }
}
