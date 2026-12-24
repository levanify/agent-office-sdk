import { LinkId } from '../model/links.ts'
import type { PdfLink } from '../model/link-regions.ts'
import type { Bookmark } from '../model/outline.ts'
import type { Pdfium } from './engine.ts'

const linkKind = 2
const webAddress = 3
const deepest = 15
const mostBookmarks = 20000
const longestTitle = 200

function pageOf(pdfium: Pdfium, handle: number, destination: number, action: number): number | undefined {
  const { calls } = pdfium
  const target = destination === 0 && action !== 0 ? calls.FPDFAction_GetDest(handle, action) : destination
  if (target === 0) return undefined
  const index = calls.FPDFDest_GetDestPageIndex(handle, target)
  return index < 0 ? undefined : index + 1
}

export function readBookmarks(pdfium: Pdfium, handle: number): readonly Bookmark[] {
  const { calls } = pdfium
  const entries: Bookmark[] = []
  const seen = new Set<number>()
  const visit = (parent: number, depth: number, around: number): void => {
    let item = calls.FPDFBookmark_GetFirstChild(handle, parent)
    while (item !== 0 && !seen.has(item) && entries.length < mostBookmarks) {
      seen.add(item)
      const bookmark = item
      const title = pdfium
        .wide((at, bytes) => calls.FPDFBookmark_GetTitle(bookmark, at, bytes))
        .replaceAll(/[\s\p{Cc}]+/gu, ' ')
        .trim()
        .slice(0, longestTitle)
      const page =
        pageOf(pdfium, handle, calls.FPDFBookmark_GetDest(handle, item), calls.FPDFBookmark_GetAction(item)) ?? around
      entries.push({ title: title === '' ? 'Untitled' : title, page, depth: Math.min(depth, deepest) })
      visit(item, depth + 1, page)
      item = calls.FPDFBookmark_GetNextSibling(handle, item)
    }
  }
  visit(0, 0, 1)
  return entries
}

export function readLinks(pdfium: Pdfium, handle: number, index: number): readonly PdfLink[] {
  const { calls } = pdfium
  const found: PdfLink[] = []
  for (let i = 0; i < calls.EPDFPage_GetAnnotCountRaw(handle, index); i++) {
    const annotation = calls.EPDFPage_GetAnnotRaw(handle, index, i)
    if (annotation === 0) continue
    const link = calls.FPDFAnnot_GetSubtype(annotation) === linkKind ? calls.FPDFAnnot_GetLink(annotation) : 0
    const box = link === 0 ? undefined : pdfium.floats(4, (at) => calls.FPDFAnnot_GetRect(annotation, at))
    if (box !== undefined) {
      const [left = 0, top = 0, right = 0, bottom = 0] = box
      const action = calls.FPDFLink_GetAction(link)
      const page = pageOf(pdfium, handle, calls.FPDFLink_GetDest(handle, link), action)
      const url =
        action !== 0 && calls.FPDFAction_GetType(action) === webAddress
          ? pdfium.narrow((at, bytes) => calls.FPDFAction_GetURIPath(handle, action, at, bytes))
          : ''
      const number = calls.EPDFAnnot_GetObjectNumber(annotation)
      const about = {
        id: LinkId.parse(number === 0 ? `l_p${index + 1}n${i}` : `l_${number}g0R`),
        page: index + 1,
        region: {
          left: Math.min(left, right),
          bottom: Math.min(top, bottom),
          right: Math.max(left, right),
          top: Math.max(top, bottom),
        },
      }
      if (page !== undefined) found.push({ ...about, destination: { kind: 'page', page } })
      else if (/^https?:\/\//i.test(url)) found.push({ ...about, destination: { kind: 'web', url } })
    }
    calls.FPDFPage_CloseAnnot(annotation)
  }
  return found
}
