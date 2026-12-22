import { isRefusal, refuse, type Refusal } from '@office/core'
import type { Pages } from '@office/draw'
import { pdfPageAt, type PdfReader, type PdfSource, type Rendition } from '@office/pdf'

function selected(reader: PdfReader, place: string | undefined): Rendition | Refusal {
  if (place === undefined && reader.count !== 1) return refuse('invalid', 'Choose a PDF page from the outline')
  const request = pdfPageAt(place ?? 'page 1')
  if (isRefusal(request)) return request
  if (!('size' in request)) return reader.render(request)
  const rendered = reader.thumbnail(request)
  if (isRefusal(rendered)) return rendered
  const { drawing } = rendered
  return {
    ...rendered,
    drawing: {
      ...drawing,
      width: drawing.width / 2,
      height: drawing.height / 2,
      instructions: [{ kind: 'group', matrix: [0.5, 0, 0, 0.5, 0, 0], inside: drawing.instructions }],
    },
  }
}
export function pages({ reader }: PdfSource, place: string | undefined): Pages | Refusal {
  const rendered = selected(reader, place)
  if (isRefusal(rendered)) return rendered
  return {
    count: 1,
    page: (index) => (index === 0 ? rendered.drawing : undefined),
    media: (key) => rendered.media.get(key),
  }
}
