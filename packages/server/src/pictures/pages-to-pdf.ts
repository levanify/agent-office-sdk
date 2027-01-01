import { Effect } from 'effect'
import type { FontBook, Pages } from '@office/draw'
import PDFDocument from 'pdfkit'
import { drawing, mediaIn, readyPictures, pictureNotes, type Drawn, type ReadyPicture } from './drawn-pictures.ts'
import { PdfPainter, type Cutting } from './pdf-painter.ts'
import { PdfPlaces } from './pdf-places.ts'

export interface PdfInfo {
  readonly title: string
  readonly author?: string | undefined
  readonly made: Date
}
export const pagesToPdf = Effect.fn('pagesToPdf')(function* (
  pages: Pages,
  fonts: FontBook,
  { title, author, made }: PdfInfo,
): Effect.fn.Return<Drawn> {
  const info = {
    Title: title,
    Producer: 'Agent Office',
    Creator: 'Agent Office',
    CreationDate: made,
    ...(author === undefined ? {} : { Author: author }),
  }
  const document = new PDFDocument({ autoFirstPage: false, font: null, info, displayTitle: true, pdfVersion: '1.7' }),
    parts: Uint8Array[] = []
  document.on('data', (part) => {
    parts.push(part)
  })
  const written = Effect.callback<Uint8Array>((resume) => {
    document
      .on('end', () => {
        resume(Effect.succeed(Buffer.concat(parts)))
      })
      .on('error', (error) => {
        resume(Effect.die(error))
      })
    document.end()
  })
  const names = new Set<string>(),
    notExact = new Set<string>(),
    pictures = new Map<string, ReadyPicture>(),
    places = new PdfPlaces(pages),
    painter = new PdfPainter(document, fonts, pictures, (picture, cut) => cutter?.(picture, cut), places.has)
  let cutter: Cutting | undefined
  for (let i = 0; i < pages.count; i++) {
    const page = pages.page(i)
    if (page === undefined) continue
    const wanted = [...mediaIn(page.instructions)].filter((name) => !names.has(name))
    for (const name of wanted) names.add(name)
    if (wanted.length > 0) cutter ??= (yield* drawing(() => import('./cut-picture.ts'))).cutterFor(fonts)
    for (const [name, picture] of yield* readyPictures(pages, wanted, fonts)) pictures.set(name, picture)
    for (const note of page.notExact) notExact.add(note)
    document.addPage({ size: [page.width, page.height], margin: 0 })
    places.write(document, i, page)
    painter.draw(page.instructions)
  }
  return { bytes: yield* written, notExact: [...notExact, ...pictureNotes(names, pictures), ...painter.notes] }
})
