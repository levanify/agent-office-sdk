import { defineType, isRefusal, UserText } from '@office/core'
import { Margin, type HasMargin } from '@office/draw'
import { z } from 'zod'
import { pdfPageAt } from './page-request.ts'

const pageLimit = 10000
const manifest = z.strictObject({ pages: z.int().positive().max(pageLimit) })
const snapshotText = (pages: number): string => JSON.stringify(manifest.parse({ pages }))
export function pageManifest(pages: number) {
  return Uint8Array.from(snapshotText(pages), (letter) => letter.charCodeAt(0))
}

export interface PdfDocument extends HasMargin {
  readonly count: number
}

export const pdfEngine = defineType<PdfDocument, PdfDocument>()({
  name: 'pdf',
  edits: [],
  inverses: [],
  empty: () => {
    throw Error('Open an uploaded PDF')
  },
  open: (snapshot) => {
    if (snapshot.length > snapshotText(pageLimit).length) throw Error('Oversized PDF page manifest')
    const text = String.fromCharCode(...snapshot)
    const { pages } = manifest.parse(JSON.parse(text))
    if (text !== snapshotText(pages)) throw Error('Invalid PDF page manifest')
    const anchorFor = (address: string) => {
      const request = pdfPageAt(address)
      return isRefusal(request) || request.page > pages ? undefined : UserText.parse(address)
    }
    return { count: pages, margin: new Margin(), anchorFor, addressOf: anchorFor }
  },
  save: (reader) => pageManifest(reader.count),
  overlaps: (_, a, b) => a === b,
  settle: () => undefined,
  putResults: () => undefined,
})
