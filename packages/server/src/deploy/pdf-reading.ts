import { Effect } from 'effect'
import { readdir, readFile } from 'node:fs/promises'
import { loadPdfium } from '@office/pdf'

export function pdfiumFile(): string {
  return import.meta.resolve('@embedpdf/pdfium/pdfium.wasm')
}

export const pdfReading = Effect.fn('pdfReading')(function* (file: string, fontFolder: URL) {
  const names = (yield* Effect.promise(() => readdir(fontFolder))).filter((name) => name.endsWith('.ttf'))
  const fonts = yield* Effect.forEach(
    names,
    (name) =>
      Effect.map(
        Effect.promise(() => readFile(new URL(name, fontFolder))),
        (bytes) => [name, bytes] as const,
      ),
    { concurrency: 'unbounded' },
  )
  const bytes = yield* Effect.promise(() => readFile(new URL(file)))
  return yield* Effect.promise(() => loadPdfium(bytes, new Map(fonts)))
})
