import { isRefusal, refuse, type Refusal } from '@office/core'
import {
  ParagraphCache,
  type FontBook,
  type Frame,
  type Instruction,
  type Matrix,
  type Media,
  type PageDrawing,
} from '@office/draw'
import { openSnapshot, readOffice, seenSlide, shapesOn } from '@office/deck'
import { openPdf } from '@office/pdf'
import type { BoardSource } from '../artifacts/served-type.ts'
export interface Part extends Frame {
  readonly label: string
}
export interface SourcePage {
  readonly label: string
  readonly drawing: PageDrawing
  readonly media: (path: string) => Media | undefined
  readonly parts: readonly Part[]
}
type ReadPage = (page: number, editable: boolean) => SourcePage | Refusal
const simple = () =>
  refuse('unsupported', 'Only plain visible text can become editable Board frames. Choose backdrop for this page.')
function pdfText(page: PageDrawing): readonly Part[] | Refusal {
  const parts: Part[] = []
  function visit(list: readonly Instruction[], matrix: Matrix, outer: boolean): Refusal | undefined {
    const [a, b, c, d, e, f] = matrix
    for (const item of list) {
      if (item.kind === 'clip' && outer) {
        const error = visit(item.inside, matrix, false)
        if (error) return error
      } else if (item.kind === 'group') {
        const [m, n, o, p, q, r] = item.matrix
        if (item.opacity !== undefined && item.opacity !== 1) return simple()
        const error = visit(
          item.inside,
          [a * m + c * n, b * m + d * n, a * o + c * p, b * o + d * p, a * q + c * r + e, b * q + d * r + f],
          false,
        )
        if (error) return error
      } else if (item.kind === 'glyphs' && a > 0 && d > 0 && b === 0 && c === 0) {
        const first = item.glyphs[0],
          last = item.glyphs.at(-1)
        if (!first || !last || item.glyphs.length !== item.text.length || item.opacity === 0) return simple()
        const x = first.x * a + e,
          y = (first.y - item.size) * d + f,
          width = (last.x + last.advance - first.x) * a,
          height = item.size * d * 1.25
        const previous = parts.at(-1)
        if (
          previous &&
          previous.y === y &&
          previous.height === height &&
          Math.abs(previous.x + previous.width - x) < 0.001
        ) {
          parts[parts.length - 1] = {
            x: previous.x,
            y,
            height,
            width: x + width - previous.x,
            label: previous.label + item.text,
          }
        } else parts.push({ x, y, width, height, label: item.text })
        if (parts.length > 256) return simple()
      } else return simple()
    }
    return undefined
  }
  return visit(page.instructions, [1, 0, 0, 1, 0, 0], true) ?? parts
}
export function importSource({ name, bytes }: BoardSource['files'][number], fonts: FontBook): ReadPage | Refusal {
  if (/\.pdf$/i.test(name)) {
    const face = (bold: boolean) => fonts.face({ family: 'Liberation Mono', bold, italic: false })
    const pdf = openPdf(bytes, face(false), face(true))
    if (isRefusal(pdf)) return pdf
    return (page, editable) => {
      const result = pdf.render({ page })
      if (isRefusal(result)) return result
      const parts = editable ? pdfText(result.drawing) : []
      if (isRefusal(parts)) return parts
      return { label: 'PDF page ' + page, drawing: result.drawing, media: (path) => result.media.get(path), parts }
    }
  }
  if (!/\.pptx$/i.test(name)) return refuse('unsupported', 'Choose a PDF or PPTX file')
  const arrived = readOffice(bytes, name)
  if (isRefusal(arrived)) return arrived
  const deck = openSnapshot(arrived.snapshot),
    cache = new ParagraphCache(fonts)
  return (page, editable) => {
    const entry = deck.slides[page - 1]
    if (!entry) return refuse('invalid', 'Choose a slide in the presentation')
    const tree = deck.tree(entry.path),
      shapes = shapesOn(tree)
    if (['0', 'false'].includes(tree?.attributes['show'] ?? '') || shapes.some((s) => s.hidden))
      return refuse('unsupported', 'Choose a slide without hidden content')
    const slide = seenSlide(deck, 'Slide ' + page, cache)
    if (isRefusal(slide)) return slide
    if (
      editable &&
      (slide.spots.length !== shapes.length ||
        shapes.some((s) => s.kind !== 'text' && s.kind !== 'shape') ||
        slide.spots.some((s) => s.linked))
    )
      return simple()
    return {
      label: 'PowerPoint slide ' + page,
      drawing: slide.page,
      media: slide.media,
      parts: editable ? slide.spots.map((spot) => ({ ...spot.frame, label: spot.text })) : [],
    }
  }
}
