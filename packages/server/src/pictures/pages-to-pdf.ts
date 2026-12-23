import type { FontBook, Pages } from '@office/draw'
import PDFDocument from 'pdfkit'
import { mediaIn, readyPictures, pictureNotes, type Drawn, type ReadyPicture } from './drawn-pictures.ts'
import { PdfPainter, type Cutting } from './pdf-painter.ts'
import { PdfPlaces } from './pdf-places.ts'

export interface PdfInfo {
  readonly title: string
  readonly author?: string | undefined
  readonly made: Date
}
export async function pagesToPdf(pages: Pages, fonts: FontBook, { title, author, made }: PdfInfo): Promise<Drawn> {
  const info = {
    Title: title,
    Producer: 'Agent Office',
    Creator: 'Agent Office',
    CreationDate: made,
    ...(author === undefined ? {} : { Author: author }),
  }
  const document = new PDFDocument({ autoFirstPage: false, font: null, info, displayTitle: true, pdfVersion: '1.7' }),
    parts: Uint8Array[] = []
  const written = new Promise<Uint8Array>((resolve, reject) => {
    document
      .on('data', (part) => {
        parts.push(part)
      })
      .on('end', () => {
        resolve(Buffer.concat(parts))
      })
      .on('error', reject)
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
    if (wanted.length > 0) cutter ??= (await import('./cut-picture.ts')).cutterFor(fonts)
    for (const [name, picture] of await readyPictures(pages, wanted, fonts)) pictures.set(name, picture)
    for (const note of page.notExact) notExact.add(note)
    document.addPage({ size: [page.width, page.height], margin: 0 })
    places.write(document, i, page)
    painter.draw(page.instructions)
  }
  document.end()
  return { bytes: await written, notExact: [...notExact, ...pictureNotes(names, pictures), ...painter.notes] }
}
