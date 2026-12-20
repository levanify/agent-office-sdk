import { isRefusal, type Refusal } from '@office/core'
import { openObjects } from './file/objects.ts'
import { pageTree } from './file/page-tree.ts'
import { renderPage, type PageRequest, type Rendition } from './layout/render-page.ts'
import { previews, type Thumbnail } from './layout/thumbnails.ts'

export type { PageRequest, Rendition, Thumbnail }
export interface PdfReader { readonly count: number; readonly render: (request: PageRequest) => Rendition | Refusal; readonly thumbnail: (request: Thumbnail) => Rendition | Refusal }

export function openPdf(bytes: Uint8Array): PdfReader | Refusal {
  const file = openObjects(bytes)
  if (isRefusal(file)) return file
  const pages = pageTree(file.root, file.resolve)
  if (isRefusal(pages)) return pages
  return { count: pages.length, thumbnail: previews(pages, file.resolve), render: (request) => renderPage(pages, file.resolve, request) }
}
