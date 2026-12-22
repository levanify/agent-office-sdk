import { defineType, isRefusal, UserText } from '@office/core'
import { Margin, type HasMargin } from '@office/draw'
import { z } from 'zod'
import { pdfPageAt } from './page-request.ts'

const manifest = z.strictObject({ pages: z.int().positive().max(10000) })
export function pageManifest(pages: number) {
  return new TextEncoder().encode(JSON.stringify(manifest.parse({ pages })))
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
    const { pages } = manifest.parse(JSON.parse(new TextDecoder().decode(snapshot)))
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
