import { readFile } from 'node:fs/promises'
import { loadPdfium, type Pdfium } from '@office/pdf'

export function pdfiumFile(): string {
  return import.meta.resolve('@embedpdf/pdfium/pdfium.wasm')
}

export async function pdfReading(file: string): Promise<Pdfium> {
  return loadPdfium(await readFile(new URL(file)))
}
