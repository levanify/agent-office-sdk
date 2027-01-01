import { defineType, isRefusal, type Refusal } from '@office/core'
import { pdfCommands, restorePages, type PdfSource } from '@office/pdf'

export const pdfType = (read: (snapshot: Uint8Array) => PdfSource | Refusal) =>
  defineType<PdfSource, PdfSource>()({
    name: 'pdf',
    edits: pdfCommands,
    inverses: [restorePages],
    empty: () => {
      throw new Error('Open an uploaded PDF')
    },
    open: (snapshot) => {
      const opened = read(snapshot)
      if (isRefusal(opened)) throw new Error(opened.message)
      return opened
    },
    save: (source) => source.copy(),
    checkpoint: (source) => source.checkpoint(),
    overlaps: (_, a, b) => a === b,
    settle: () => undefined,
    putResults: () => undefined,
  })
