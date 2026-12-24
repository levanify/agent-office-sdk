import { isRefusal, refuse, type Refusal } from '@office/core'
import { destinations, type Bookmark } from '../model/outline.ts'
import type { Pdfium } from './engine.ts'
import { outlined } from './link-edits.ts'
import { readWithPdfium, type PdfiumFile } from './open.ts'
import { CopiedPages } from './page-copies.ts'
import { written } from './stored-objects.ts'

export interface ChosenPages {
  readonly bytes: Uint8Array
  readonly pages?: readonly string[] | undefined
}
export interface JoinedPages {
  readonly bytes: Uint8Array
  readonly lineage: readonly { readonly source: number; readonly page: string }[]
  readonly omitted: number
}

const damaged = () => refuse('unsupported', 'The pages of this PDF cannot be copied')

function opened(pdfium: Pdfium, bytes: Uint8Array): PdfiumFile | Refusal {
  const first = readWithPdfium(pdfium, bytes)
  if (isRefusal(first)) return first
  if (pdfium.calls.EPDF_IsEncrypted(first.document()))
    return refuse('unsupported', 'The author of this PDF protected it against copying its pages')
  const plain = pdfium.changed(bytes, () => true)
  return plain === undefined ? damaged() : readWithPdfium(pdfium, plain)
}

export function joinPages(pdfium: Pdfium, sources: readonly ChosenPages[]): JoinedPages | Refusal {
  const copies = new CopiedPages()
  const lineage: { readonly source: number; readonly page: string }[] = []
  const marks: Bookmark[] = []
  for (const [source, { bytes, pages }] of sources.entries()) {
    const file = opened(pdfium, bytes)
    if (isRefusal(file)) return file
    const ids = file.pages.map(({ id }) => id)
    const chosen = pages ?? ids
    const indexes = chosen.map((id) => ids.indexOf(id))
    if (indexes.includes(-1)) return refuse('deleted', 'Choose a current PDF page')
    if (new Set(indexes).size !== indexes.length) return refuse('invalid', 'Choose distinct PDF pages from each source')
    const above: number[] = []
    for (const { title, depth, page } of file.outline()) {
      while ((above.at(-1) ?? -1) >= depth) above.pop()
      const place = indexes.indexOf(page - 1)
      if (place < 0) continue
      marks.push({ title, depth: above.length, page: lineage.length + place + 1 })
      above.push(depth)
    }
    copies.add(file, indexes)
    for (const page of chosen) lineage.push({ source, page })
  }
  const bytes = written(copies.finished(), 'trailer\r\n<</Root 1 0 R/Size 0>>\r\n')
  const file = readWithPdfium(pdfium, bytes)
  if (isRefusal(file) || file.pages.length !== lineage.length) return damaged()
  const outline = destinations(file.targets, marks)
  const isMarked = outline !== undefined && outline.length > 0
  const saved = pdfium.changed(bytes, isMarked ? outlined(pdfium, file.pages, outline) : () => true)
  return saved === undefined ? damaged() : { bytes: saved, lineage, omitted: copies.omitted }
}
