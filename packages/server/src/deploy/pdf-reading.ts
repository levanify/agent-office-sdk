import { readdir, readFile } from 'node:fs/promises'
import { loadPdfium, type Pdfium } from '@office/pdf'

export function pdfiumFile(): string {
  return import.meta.resolve('@embedpdf/pdfium/pdfium.wasm')
}

export async function pdfReading(file: string, fontFolder: URL): Promise<Pdfium> {
  const names = (await readdir(fontFolder)).filter((name) => name.endsWith('.ttf'))
  const fonts = names.map(async (name) => [name, await readFile(new URL(name, fontFolder))] as const)
  return loadPdfium(await readFile(new URL(file)), new Map(await Promise.all(fonts)))
}
