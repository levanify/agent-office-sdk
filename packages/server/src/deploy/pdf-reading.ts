import { Effect } from 'effect'
import { readdir, readFile } from 'node:fs/promises'
import { loadPdfium } from '@office/pdf'
import { onDisk } from '../store/db/trouble.ts'

export function pdfiumFile(): string {
  return import.meta.resolve('@embedpdf/pdfium/pdfium.wasm')
}

export const pdfReading = Effect.fn('pdfReading')(function* (file: string, fontFolder: URL) {
  const names = (yield* onDisk(() => readdir(fontFolder))).filter((name) => name.endsWith('.ttf'))
  const fonts = yield* Effect.forEach(
    names,
    (name) =>
      Effect.map(
        onDisk(() => readFile(new URL(name, fontFolder))),
        (bytes) => [name, bytes] as const,
      ),
    { concurrency: 'unbounded' },
  )
  const bytes = yield* onDisk(() => readFile(new URL(file)))
  return yield* onDisk(() => loadPdfium(bytes, new Map(fonts)))
})
