import type { FontBook, Pages } from '@office/draw'
import PDFDocument from 'pdfkit'
import { mediaIn, readyPictures, pictureNotes, type Drawn, type ReadyPicture } from './drawn-pictures.ts'
import { PdfPainter, slideName, type Cutting } from './pdf-painter.ts'

export interface PdfInfo {
  readonly title: string
  readonly author?: string | undefined
  readonly made: Date
}
function slidesIn(pages: Pages): ReadonlySet<number> {
  const found = new Set<number>()
  for (let i = 0; i < pages.count; i++) {
    const number = pages.page(i)?.sourceNumber
    if (number !== undefined) found.add(number)
  }
  return found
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
    painter = new PdfPainter(
      document,
      fonts,
      pictures,
      (picture, cut) => cutter?.(picture, cut),
      (slide) => (slides ??= slidesIn(pages)).has(slide),
    )
  let cutter: Cutting | undefined, slides: ReadonlySet<number> | undefined
  let last = ''
  for (let i = 0; i < pages.count; i++) {
    const page = pages.page(i)
    if (page === undefined) continue
    const wanted = [...mediaIn(page.instructions)].filter((name) => !names.has(name))
    for (const name of wanted) names.add(name)
    if (wanted.length > 0) cutter ??= (await import('./cut-picture.ts')).cutterFor(fonts)
    for (const [name, picture] of await readyPictures(pages, wanted, fonts)) pictures.set(name, picture)
    for (const note of page.notExact) notExact.add(note)
    document.addPage({ size: [page.width, page.height], margin: 0 })
    if (page.sourceNumber !== undefined) document.addNamedDestination(slideName(page.sourceNumber))
    if (page.title !== '' && page.title !== last) {
      document.outline.addItem(page.title)
      last = page.title
    }
    painter.draw(page.instructions)
  }
  document.end()
  return { bytes: await written, notExact: [...notExact, ...pictureNotes(names, pictures), ...painter.notes] }
}
