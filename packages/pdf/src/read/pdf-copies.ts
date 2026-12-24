import { isRefusal, type Refusal } from '@office/core'
import { combine, split, type FileInput } from '../file/page-files.ts'
import type { Pdfium } from '../pdfium/engine.ts'
import { joinPages, type JoinedPages } from '../pdfium/page-files.ts'
import { openPdf } from './open-pdf.ts'

export interface PdfCopies {
  readonly combine: (files: readonly FileInput[]) => JoinedPages | Refusal
  readonly split: (bytes: Uint8Array, partitions: readonly (readonly string[])[]) => readonly JoinedPages[] | Refusal
}

export function pdfCopies(pdfium?: Pdfium): PdfCopies {
  return {
    combine: (files) => {
      const own = combine(openPdf, files)
      return isRefusal(own) && pdfium !== undefined ? joinPages(pdfium, files) : own
    },
    split: (bytes, partitions) => {
      const own = split(openPdf, bytes, partitions)
      if (!isRefusal(own) || pdfium === undefined) return own
      const parts: JoinedPages[] = []
      for (const pages of partitions) {
        const part = joinPages(pdfium, [{ bytes, pages }])
        if (isRefusal(part)) return part
        parts.push(part)
      }
      return parts
    },
  }
}
