import { readFile } from 'node:fs/promises'
import { drawText, layoutText, loadFonts, type FontBook, type Paragraph } from '@office/draw'
import { type Pdfium } from '@office/pdf'
import { pagesToPdf, pdfiumFile, pdfReading } from '@office/server'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url)
const font = { family: 'Liberation Serif', bold: false, italic: false }

function paragraph(text: string): Paragraph {
  return {
    runs: [{ text, font, size: 14, colour: '#000000' }],
    empty: { font, size: 14 },
    align: 'left',
    left: 0,
    right: 0,
    first: 0,
    line: { kind: 'percent', value: 100 },
    before: 0,
    after: 0,
    tabs: [],
    tabEvery: 36,
    rightToLeft: false,
  }
}

export const readingPdfs = (): Promise<Pdfium> => pdfReading(pdfiumFile(), fontFolder)

export async function ordinaryPdf(sheets: readonly (readonly string[])[], book?: FontBook): Promise<Uint8Array> {
  const fonts = book ?? (await loadFonts((file) => readFile(new URL(file, fontFolder))))
  const pages = {
    count: sheets.length,
    media: () => undefined,
    page: (index: number) => {
      const frame = { x: 60, y: 60, width: 480, height: 400 }
      const box = { frame, wrap: true, anchor: 'top' } as const
      const layout = layoutText((sheets[index] ?? []).map(paragraph), box, fonts)
      return { title: 'Sheet', width: 600, height: 800, instructions: drawText(layout), notExact: [] }
    },
  }
  return (await pagesToPdf(pages, fonts, { title: 'Ordinary', made: new Date(0) })).bytes
}

export function protectedPdf(pdfium: Pdfium, bytes: Uint8Array, password: string, allowed: number): Uint8Array {
  const saved = pdfium.changed(bytes, (file) => pdfium.calls.EPDF_SetEncryption(file, password, 'owner', allowed))
  if (saved === undefined) throw Error('Cannot protect the test PDF')
  return saved
}
