import type { Outline } from '../model/outline.ts'
import { pageId } from '../model/outline.ts'
import type { RegionEdit, SavedRegion } from '../model/link-regions.ts'
import type { Retarget } from '../model/links.ts'
import { annotationKinds, ownKey } from './annotations.ts'
import type { Pdfium } from './engine.ts'
import type { Change } from './page-edits.ts'
import type { PdfPage } from './pages.ts'

const wholePage = 2

const placeOf = (pages: readonly PdfPage[], target: string): number =>
  pages.findIndex(({ id }) => pageId(id) === target)

function fitting(pdfium: Pdfium, handle: number, index: number): number {
  return pdfium.onPage(handle, index, (page) => pdfium.calls.EPDFDest_CreateView(page, wholePage, 0, 0)) ?? 0
}

function numberOf(link: string): number {
  return Number(/^l_(\d+)g0R$/.exec(link)?.[1] ?? 0)
}

function onLink(pdfium: Pdfium, handle: number, link: string, run: (annotation: number) => boolean): boolean {
  const { calls } = pdfium
  const number = numberOf(link)
  if (number === 0) return false
  for (let page = 0; page < calls.FPDF_GetPageCount(handle); page++)
    for (let at = 0; at < calls.EPDFPage_GetAnnotCountRaw(handle, page); at++) {
      const annotation = calls.EPDFPage_GetAnnotRaw(handle, page, at)
      if (annotation === 0) continue
      const found = calls.EPDFAnnot_GetObjectNumber(annotation) === number
      const worked = found && run(annotation)
      calls.FPDFPage_CloseAnnot(annotation)
      if (found) return worked
    }
  return false
}

function pointed(
  pdfium: Pdfium,
  handle: number,
  annotation: number,
  pages: readonly PdfPage[],
  names: ReadonlyMap<string, string>,
  { region, destination }: SavedRegion,
): boolean {
  const { calls } = pdfium
  const target =
    destination.kind === 'page'
      ? destination.target
      : destination.kind === 'named'
        ? names.get(destination.name)
        : undefined
  if (target === undefined && destination.kind !== 'web') return false
  const action =
    destination.kind === 'web'
      ? calls.EPDFAction_CreateURI(handle, destination.url)
      : calls.EPDFAction_CreateGoTo(handle, fitting(pdfium, handle, placeOf(pages, target ?? '')))
  const own = destination.kind === 'named' ? JSON.stringify({ anchor: destination.name }) : ''
  return (
    action !== 0 &&
    calls.EPDFAnnot_SetAction(annotation, action) &&
    pdfium.withFloats([region.left, region.top, region.right, region.bottom], (at) =>
      calls.FPDFAnnot_SetRect(annotation, at),
    ) &&
    pdfium.withText(own, (at) => calls.FPDFAnnot_SetStringValue(annotation, ownKey, at))
  )
}

export function regionChange(
  pdfium: Pdfium,
  pages: readonly PdfPage[],
  known: ReadonlyMap<string, string>,
  { id, before, after, anchor }: RegionEdit,
): Change | undefined {
  const { calls } = pdfium
  const names = new Map(known)
  if (anchor !== null) {
    if (anchor.after === null) names.delete(anchor.name)
    else names.set(anchor.name, anchor.after)
  }
  const named = (doc: number): boolean =>
    anchor === null ||
    (anchor.after === null
      ? calls.EPDFNamedDest_Remove(doc, anchor.name)
      : calls.EPDFNamedDest_SetDest(doc, anchor.name, fitting(pdfium, doc, placeOf(pages, anchor.after))))
  const linked = (doc: number): boolean => {
    if (after === null) return calls.EPDFPage_RemoveAnnotRaw(doc, ...rawPlace(pdfium, doc, id))
    if (before !== null && before.page === after.page)
      return onLink(pdfium, doc, id, (annotation) => pointed(pdfium, doc, annotation, pages, names, after))
    if (before !== null) return false
    return (
      pdfium.onPage(doc, placeOf(pages, after.page), (page) => {
        const annotation = calls.EPDFPage_CreateAnnot(page, annotationKinds.link)
        if (annotation === 0) return false
        const worked =
          calls.EPDFAnnot_GetObjectNumber(annotation) === numberOf(id) &&
          calls.FPDFAnnot_SetBorder(annotation, 0, 0, 0) &&
          pointed(pdfium, doc, annotation, pages, names, after)
        calls.FPDFPage_CloseAnnot(annotation)
        return worked
      }) ?? false
    )
  }
  return (doc) => linked(doc) && named(doc)
}

function rawPlace(pdfium: Pdfium, handle: number, link: string): readonly [number, number] {
  const { calls } = pdfium
  const number = numberOf(link)
  for (let page = 0; page < calls.FPDF_GetPageCount(handle); page++)
    for (let at = 0; at < calls.EPDFPage_GetAnnotCountRaw(handle, page); at++) {
      const annotation = calls.EPDFPage_GetAnnotRaw(handle, page, at)
      if (annotation === 0) continue
      const found = calls.EPDFAnnot_GetObjectNumber(annotation) === number
      calls.FPDFPage_CloseAnnot(annotation)
      if (found) return [page, at]
    }
  return [-1, -1]
}

export function retargeted(pdfium: Pdfium, pages: readonly PdfPage[], { id, after }: Retarget): Change {
  const { calls } = pdfium
  return (doc) =>
    onLink(pdfium, doc, id, (annotation) =>
      calls.EPDFAnnot_SetAction(
        annotation,
        calls.EPDFAction_CreateGoTo(doc, fitting(pdfium, doc, placeOf(pages, after))),
      ),
    )
}

export function outlined(pdfium: Pdfium, pages: readonly PdfPage[], outline: Outline): Change {
  const { calls } = pdfium
  return (doc) => {
    if (!calls.EPDFBookmark_Clear(doc)) return false
    const parents: number[] = []
    for (const { title, target, depth } of outline) {
      const item = pdfium.withText(title, (at) => calls.EPDFBookmark_AppendChild(doc, parents[depth - 1] ?? 0, at))
      if (item === 0 || !calls.EPDFBookmark_SetDest(doc, item, fitting(pdfium, doc, placeOf(pages, target))))
        return false
      parents[depth] = item
      parents.length = depth + 1
    }
    return true
  }
}
