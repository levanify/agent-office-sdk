import { Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { ReviewEntry, type StoredReview } from '../model/annotation-review.ts'
import type { VisibleGlyph } from '../model/markup.ts'
import { Mark, type Marked } from '../model/markup.ts'
import { Figure, type DrawingEntry } from '../model/page-drawing.ts'
import { pageId } from '../model/outline.ts'
import { transform } from '../model/page-space.ts'
import { quad } from '../model/glyph.ts'
import type { PdfLink } from '../model/link-regions.ts'
import type { Pdfium } from './engine.ts'
import { readLink } from './navigation.ts'
import type { PdfPage } from './pages.ts'

export const ownKey = 'AgentOffice'
export const annotationKinds = Object.freeze({
  text: 1,
  link: 2,
  highlight: 9,
  underline: 10,
  strike: 12,
  stamp: 13,
  ink: 15,
  widget: 20,
})

const strip = Schema.Tuple([Schema.Finite, Schema.Finite, Schema.Finite, Schema.Finite, Schema.Finite])
const Own = Schema.Union([
  Schema.Struct({ mark: Mark, strips: Schema.Array(strip).check(Schema.isMinLength(1), Schema.isMaxLength(256)) }),
  Schema.Struct({ figure: Figure }),
  Schema.Struct({ review: ReviewEntry }),
  Schema.Struct({ anchor: Schema.String }),
])
export type Own = typeof Own.Type

export interface Widgets {
  readonly page: number
  readonly at: number
}
export interface Annotations {
  readonly marks: ReadonlyMap<string, Marked>
  readonly figures: ReadonlyMap<string, DrawingEntry>
  readonly reviews: ReadonlyMap<string, StoredReview>
  readonly links: readonly PdfLink[]
  readonly widgets: readonly Widgets[]
}

export function ownOf(pdfium: Pdfium, annotation: number): Own | undefined {
  const { calls } = pdfium
  if (!calls.FPDFAnnot_HasKey(annotation, ownKey)) return undefined
  const text = pdfium.wide((at, bytes) => calls.FPDFAnnot_GetStringValue(annotation, ownKey, at, bytes))
  try {
    return Result.getOrUndefined(readAs(Own, JSON.parse(text)))
  } catch (error) {
    if (error instanceof SyntaxError) return undefined
    throw error
  }
}

export function readAnnotations(pdfium: Pdfium, handle: number, pages: readonly PdfPage[]): Annotations {
  const { calls } = pdfium
  const marks = new Map<string, Marked>()
  const figures = new Map<string, DrawingEntry>()
  const reviews = new Map<string, StoredReview>()
  const links: PdfLink[] = []
  const widgets: Widgets[] = []
  for (const [index, page] of pages.entries()) {
    const target = pageId(page.id)
    for (let at = 0; at < calls.EPDFPage_GetAnnotCountRaw(handle, index); at++) {
      const annotation = calls.EPDFPage_GetAnnotRaw(handle, index, at)
      if (annotation === 0) continue
      const kind = calls.FPDFAnnot_GetSubtype(annotation)
      const own = ownOf(pdfium, annotation)
      if (kind === annotationKinds.widget) widgets.push({ page: index, at })
      else if (kind === annotationKinds.link) {
        const name = own !== undefined && 'anchor' in own ? own.anchor : undefined
        const link = readLink(pdfium, handle, index, at, annotation, name)
        if (link !== undefined) links.push(link)
      } else if (own !== undefined && 'mark' in own) {
        const matrix = transform(page, 1, 0, 0)
        const glyphs: readonly VisibleGlyph[] = own.strips.map(([left, bottom, right, top, baseline]) => {
          const box = { left, bottom, right, top }
          return { ...box, baseline, quad: quad(matrix, box) }
        })
        marks.set(own.mark.id, { mark: { ...own.mark, target }, glyphs })
      } else if (own !== undefined && 'figure' in own) figures.set(own.figure.id, { figure: { ...own.figure, target } })
      else if (own !== undefined && 'review' in own) reviews.set(own.review.id, { entry: { ...own.review, target } })
      calls.FPDFPage_CloseAnnot(annotation)
    }
  }
  const inOrder = new Map([...reviews].sort(([, a], [, b]) => a.entry.position - b.entry.position))
  return { marks, figures, reviews: inOrder, links, widgets }
}
