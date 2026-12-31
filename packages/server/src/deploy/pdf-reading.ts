import { Effect } from 'effect'
import { readdir, readFile } from 'node:fs/promises'
import { loadPdfium } from '@office/pdf'

export function pdfiumFile(): string {
  return import.meta.resolve('@embedpdf/pdfium/pdfium.wasm')
}

export const pdfReading = Effect.fn('pdfReading')(function* (file: string, fontFolder: URL) {
  const names = (yield* Effect.promise(() => readdir(fontFolder))).filter((name) => name.endsWith('.ttf'))
  const fonts = names.map((name) =>
    Effect.gen(function* () {
      return [name, yield* Effect.promise(() => readFile(new URL(name, fontFolder)))] as const
    }),
  )
  return yield* outside(() =>
    loadPdfium(
      yield * Effect.promise(() => readFile(new URL(file))),
      new Map(yield * Effect.all(fonts, { concurrency: 'unbounded' })),
    ),
  )
})
