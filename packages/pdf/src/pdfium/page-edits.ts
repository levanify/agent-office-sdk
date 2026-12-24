import { refuse, type Refusal } from '@office/core'
import { invalid, stale, type PageChange } from '../model/page-arrangement.ts'
import type { PageUpdate } from '../model/page-insertion.ts'
import { pageId } from '../model/outline.ts'
import type { Pdfium } from './engine.ts'
import type { PdfPage } from './pages.ts'

const wholePage = 2
const linkKind = 2

export type Change = (handle: number) => boolean

function indexesOf(pages: readonly PdfPage[], ids: readonly string[]): readonly number[] | undefined {
  const places = new Map(pages.map(({ id }, i) => [id, i]))
  const found = ids.flatMap((id) => places.get(id) ?? [])
  return found.length === ids.length ? found : undefined
}

function targetOf(pdfium: Pdfium, handle: number, destination: number, action: number): number {
  const { calls } = pdfium
  const target = destination === 0 && action !== 0 ? calls.FPDFAction_GetDest(handle, action) : destination
  return target === 0 ? -1 : calls.FPDFDest_GetDestPageIndex(handle, target)
}

function bookmarksInto(pdfium: Pdfium, handle: number, removed: ReadonlySet<number>): readonly number[] {
  const { calls } = pdfium
  const found: number[] = []
  const seen = new Set<number>()
  const visit = (parent: number): void => {
    let item = calls.FPDFBookmark_GetFirstChild(handle, parent)
    while (item !== 0 && !seen.has(item)) {
      seen.add(item)
      const target = calls.FPDFBookmark_GetDest(handle, item)
      if (removed.has(targetOf(pdfium, handle, target, calls.FPDFBookmark_GetAction(item)))) found.push(item)
      visit(item)
      item = calls.FPDFBookmark_GetNextSibling(handle, item)
    }
  }
  visit(0)
  return found
}

function eachLinkInto(
  pdfium: Pdfium,
  handle: number,
  removed: ReadonlySet<number>,
  run: (page: number, annotation: number) => void,
): void {
  const { calls } = pdfium
  for (let page = 0; page < calls.FPDF_GetPageCount(handle); page++) {
    if (removed.has(page)) continue
    for (let i = 0; i < calls.EPDFPage_GetAnnotCountRaw(handle, page); i++) {
      const annotation = calls.EPDFPage_GetAnnotRaw(handle, page, i)
      if (annotation === 0) continue
      const link = calls.FPDFAnnot_GetSubtype(annotation) === linkKind ? calls.FPDFAnnot_GetLink(annotation) : 0
      if (
        link !== 0 &&
        removed.has(targetOf(pdfium, handle, calls.FPDFLink_GetDest(handle, link), calls.FPDFLink_GetAction(link)))
      )
        run(page, annotation)
      calls.FPDFPage_CloseAnnot(annotation)
    }
  }
}

export function incoming(pdfium: Pdfium, handle: number, removed: ReadonlySet<number>): boolean {
  let found = bookmarksInto(pdfium, handle, removed).length > 0
  eachLinkInto(pdfium, handle, removed, () => (found = true))
  return found
}

function redirected(pdfium: Pdfium, handle: number, removed: ReadonlySet<number>, target: number): boolean {
  const { calls } = pdfium
  const fit = () => pdfium.onPage(handle, target, (page) => calls.EPDFDest_CreateView(page, wholePage, 0, 0)) ?? 0
  const marks = bookmarksInto(pdfium, handle, removed)
  let worked = marks.every((item) => calls.EPDFBookmark_SetDest(handle, item, fit()))
  eachLinkInto(pdfium, handle, removed, (_, annotation) => {
    worked = calls.EPDFAnnot_SetAction(annotation, calls.EPDFAction_CreateGoTo(handle, fit())) && worked
  })
  return worked
}

export function pageChange(
  pdfium: Pdfium,
  handle: number,
  pages: readonly PdfPage[],
  step: PageChange,
): Change | Refusal {
  const { calls } = pdfium
  if (
    step.prior.length !== pages.length ||
    pages.some(({ id, angle }, i) => step.prior[i]?.id !== id || step.prior[i].angle !== angle)
  )
    return stale()
  const chosen = indexesOf(pages, step.ids)
  if (chosen === undefined) return refuse('deleted', 'Choose current page references')
  const picked = new Set(chosen)
  if (picked.size !== step.ids.length) return invalid()
  if ('media' in step) {
    const [left = 0, bottom = 0, right = 0, top = 0] = step.media
    const [cropLeft = 0, cropBottom = 0, cropRight = 0, cropTop = 0] = step.crop
    if (step.scale !== 1) return refuse('unsupported', 'Keep the scale at 1 on this PDF')
    if (
      left >= right ||
      bottom >= top ||
      cropLeft < left ||
      cropBottom < bottom ||
      cropRight > right ||
      cropTop > top ||
      cropLeft >= cropRight ||
      cropBottom >= cropTop
    )
      return refuse('invalid', 'Choose a crop inside the page')
    return (doc) =>
      chosen.every((index) =>
        pdfium.onPage(doc, index, (page) => {
          calls.FPDFPage_SetMediaBox(page, left, bottom, right, top)
          calls.FPDFPage_SetCropBox(page, cropLeft, cropBottom, cropRight, cropTop)
          return true
        }),
      )
  }
  if ('angle' in step)
    return (doc) =>
      chosen.every((index) =>
        pdfium.onPage(doc, index, (page) => {
          calls.FPDFPage_SetRotation(page, step.angle / 90)
          return true
        }),
      )
  const other = 'before' in step ? step.before : step.redirect
  const place = other === null ? undefined : pages.findIndex(({ id }) => id === other)
  if (place !== undefined && picked.has(place)) return invalid()
  if (place === -1) return refuse('deleted', 'Choose current page references')
  if ('before' in step) {
    const rest = pages.flatMap((_, i) => (picked.has(i) ? [] : [i]))
    const to = place === undefined ? rest.length : rest.indexOf(place)
    return (doc) => pdfium.withIntegers(chosen, (at) => calls.FPDF_MovePages(doc, at, chosen.length, to))
  }
  if (picked.size === pages.length) return invalid()
  if (place === undefined && incoming(pdfium, handle, picked))
    return refuse('invalid', 'Review incoming page references and choose a surviving destination')
  return (doc) => {
    if (place !== undefined && !redirected(pdfium, doc, picked, place)) return false
    for (const index of [...chosen].sort((a, b) => b - a)) calls.FPDFPage_Delete(doc, index)
    return true
  }
}

export function insertion(pdfium: Pdfium, pages: readonly PdfPage[], change: PageUpdate): Change | undefined {
  const { calls } = pdfium
  if (!change.append) {
    const index = pages.findIndex(({ id }) => pageId(id) === change.id)
    if (index < 0 || pages.length === 1) return undefined
    return (doc) => {
      calls.FPDFPage_Delete(doc, index)
      return true
    }
  }
  const after = change.after === null ? -1 : pages.findIndex(({ id }) => pageId(id) === change.after)
  if (change.after !== null && after < 0) return undefined
  return (doc) => {
    const page = calls.FPDFPage_New(doc, after + 1, change.width, change.height)
    if (page === 0) return false
    calls.FPDFPage_SetRotation(page, change.rotation / 90)
    calls.FPDF_ClosePage(page)
    return pageId(calls.EPDFDoc_GetPageObjectNumberByIndex(doc, after + 1) + ' 0 R') === change.id
  }
}
