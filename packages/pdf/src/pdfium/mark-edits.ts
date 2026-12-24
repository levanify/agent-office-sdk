import type { ReviewChange } from '../model/annotation-review.ts'
import { geometry } from '../model/drawing-geometry.ts'
import type { Glyph } from '../model/glyph.ts'
import { markHeight, type Mark, type MarkUpdate, type VisibleGlyph } from '../model/markup.ts'
import type { FigureEdit } from '../model/page-drawing.ts'
import { pageId } from '../model/outline.ts'
import { annotationKinds, ownKey, ownOf, type Own } from './annotations.ts'
import type { Pdfium } from './engine.ts'
import type { Change } from './page-edits.ts'
import type { PdfPage } from './pages.ts'

const multiply = 1
const hidden = 2
const printed = 4
const normalLook = 0
const fillColour = 0

const short = (value: number): string => String(Number(value.toFixed(3)))
const channels = (color: string): readonly [number, number, number] => [
  Number.parseInt(color.slice(1, 3), 16),
  Number.parseInt(color.slice(3, 5), 16),
  Number.parseInt(color.slice(5, 7), 16),
]
const ink = (color: string): string =>
  channels(color)
    .map((value) => short(value / 255))
    .join(' ') + ' RG 1 J 1 j '

export function rowsOf<T extends Glyph>(glyphs: readonly T[]): readonly T[] {
  const rows: T[] = []
  for (const glyph of glyphs) {
    const row = rows.at(-1)
    if (
      row !== undefined &&
      Math.abs(row.bottom - glyph.bottom) < (glyph.top - glyph.bottom) / 4 &&
      glyph.left >= row.left
    )
      rows[rows.length - 1] = {
        ...row,
        right: Math.max(row.right, glyph.right),
        bottom: Math.min(row.bottom, glyph.bottom),
        top: Math.max(row.top, glyph.top),
      }
    else rows.push(glyph)
  }
  return rows
}

function around(boxes: readonly Glyph[], margin: number): Glyph {
  return {
    left: Math.min(...boxes.map((box) => box.left)) - margin,
    bottom: Math.min(...boxes.map((box) => box.bottom)) - margin,
    right: Math.max(...boxes.map((box) => box.right)) + margin,
    top: Math.max(...boxes.map((box) => box.top)) + margin,
  }
}

const placeOf = (pages: readonly PdfPage[], target: string): number =>
  pages.findIndex(({ id }) => pageId(id) === target)

const nameOf = (own: Own): string | undefined =>
  'mark' in own ? own.mark.id : 'figure' in own ? own.figure.id : 'review' in own ? own.review.id : undefined

function removed(pdfium: Pdfium, handle: number, index: number, id: string): boolean {
  const { calls } = pdfium
  for (let at = 0; at < calls.EPDFPage_GetAnnotCountRaw(handle, index); at++) {
    const annotation = calls.EPDFPage_GetAnnotRaw(handle, index, at)
    if (annotation === 0) continue
    const own = ownOf(pdfium, annotation)
    calls.FPDFPage_CloseAnnot(annotation)
    if (own !== undefined && nameOf(own) === id) return calls.EPDFPage_RemoveAnnotRaw(handle, index, at)
  }
  return false
}

function added(
  pdfium: Pdfium,
  handle: number,
  index: number,
  kind: number,
  box: Glyph,
  own: Own,
  finish: (annotation: number, page: number) => boolean,
): boolean {
  const { calls } = pdfium
  const text = (annotation: number, key: string, value: string) =>
    pdfium.withText(value, (at) => calls.FPDFAnnot_SetStringValue(annotation, key, at))
  return (
    pdfium.onPage(handle, index, (page) => {
      const annotation = calls.EPDFPage_CreateAnnot(page, kind)
      if (annotation === 0) return false
      const worked =
        pdfium.withFloats([box.left, box.top, box.right, box.bottom], (at) =>
          calls.FPDFAnnot_SetRect(annotation, at),
        ) &&
        calls.FPDFAnnot_SetFlags(annotation, printed) &&
        text(annotation, 'NM', nameOf(own) ?? '') &&
        text(annotation, ownKey, JSON.stringify(own)) &&
        finish(annotation, page)
      calls.FPDFPage_CloseAnnot(annotation)
      return worked
    }) ?? false
  )
}

export function markChange(
  pdfium: Pdfium,
  pages: readonly PdfPage[],
  { mark, after }: MarkUpdate,
  glyphs: readonly VisibleGlyph[],
): Change | undefined {
  const { calls } = pdfium
  const index = placeOf(pages, mark.target)
  if (index < 0) return undefined
  if (!after) return (doc) => removed(pdfium, doc, index, mark.id)
  if (glyphs.length !== mark.count) return undefined
  const rows = rowsOf(glyphs)
  const [red, green, blue] = channels(mark.color)
  const strips = glyphs.map(({ left, bottom, right, top, baseline }) => [left, bottom, right, top, baseline] as const)
  const look = (width: number): string =>
    ink(mark.color) +
    `${short(width)} w ` +
    rows
      .map((row) => {
        const height = short(markHeight(mark, row))
        return `${short(row.left)} ${height} m ${short(row.right)} ${height} l S`
      })
      .join(' ')
  return (doc) =>
    added(
      pdfium,
      doc,
      index,
      annotationKinds[mark.kind],
      around(glyphs, mark.thickness ?? 0),
      { mark, strips },
      (annotation) =>
        calls.EPDFAnnot_SetColor(annotation, fillColour, red, green, blue) &&
        rows.every(({ left, bottom, right, top }) =>
          pdfium.withFloats([left, top, right, top, left, bottom, right, bottom], (at) =>
            calls.FPDFAnnot_AppendAttachmentPoints(annotation, at),
          ),
        ) &&
        (mark.thickness === undefined
          ? calls.EPDFAnnot_GenerateAppearanceWithBlend(annotation, multiply)
          : pdfium.withText(look(mark.thickness), (at) => calls.FPDFAnnot_SetAP(annotation, normalLook, at))),
    )
}

export function figureChange(pdfium: Pdfium, pages: readonly PdfPage[], edit: FigureEdit): Change | undefined {
  const { calls } = pdfium
  const index = placeOf(pages, edit.target)
  if (index < 0) return undefined
  const { before, after } = edit
  return (doc) => {
    if (before !== null && !removed(pdfium, doc, index, before.id)) return false
    if (after === null) return true
    const { lines, paths, bounds, color } = geometry(after)
    const [red, green, blue] = channels(color)
    const look =
      ink(color) +
      lines
        .map(
          ({ from, to, width }) =>
            `${short(width)} w ${short(from.x)} ${short(from.y)} m ${short(to.x)} ${short(to.y)} l S`,
        )
        .join(' ')
    return added(pdfium, doc, index, annotationKinds[after.kind], bounds, { figure: after }, (annotation) => {
      const stroked = paths.every((path) =>
        pdfium.withFloats(
          path.flatMap(({ x, y }) => [x, y]),
          (at) => calls.FPDFAnnot_AddInkStroke(annotation, at, path.length) >= 0,
        ),
      )
      return (
        stroked &&
        calls.EPDFAnnot_SetColor(annotation, fillColour, red, green, blue) &&
        pdfium.withText(look, (at) => calls.FPDFAnnot_SetAP(annotation, normalLook, at))
      )
    })
  }
}

export function reviewChange(
  pdfium: Pdfium,
  pages: readonly PdfPage[],
  { entry, adding }: ReviewChange,
): Change | undefined {
  const { calls } = pdfium
  const index = placeOf(pages, entry.target)
  if (index < 0) return undefined
  if (!adding) return (doc) => removed(pdfium, doc, index, entry.id)
  const box = { left: 0, bottom: 0, right: 1, top: 1 }
  return (doc) =>
    added(pdfium, doc, index, annotationKinds.text, box, { review: entry }, (annotation, page) => {
      const parent = pdfium.withText(entry.annotation, (at) => calls.EPDFPage_GetAnnotByName(page, at))
      if (parent === 0) return false
      const linked = calls.EPDFAnnot_SetLinkedAnnot(annotation, 'IRT', parent)
      calls.FPDFPage_CloseAnnot(parent)
      const said = entry.reply ?? entry.state
      return (
        linked &&
        calls.FPDFAnnot_SetFlags(annotation, hidden) &&
        pdfium.withText(entry.author, (at) => calls.FPDFAnnot_SetStringValue(annotation, 'T', at)) &&
        pdfium.withText(said, (at) => calls.FPDFAnnot_SetStringValue(annotation, 'Contents', at))
      )
    })
}

export function markedGlyphs(visible: readonly VisibleGlyph[], { start, count }: Mark): readonly VisibleGlyph[] {
  return visible.slice(start, start + count)
}
