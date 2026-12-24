import { readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { loadPdfium, type Pdfium } from '@office/pdf'

export async function pdfReading(): Promise<Pdfium> {
  return loadPdfium(await readFile(fileURLToPath(import.meta.resolve('@embedpdf/pdfium/pdfium.wasm'))))
}
