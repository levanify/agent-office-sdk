import { readFile } from 'node:fs/promises'
import { describe, expect, it } from 'vitest'
import { drawText, layoutText, loadFonts, plainParagraph, type Pages } from '@office/draw'
import { pageToPng } from './page-to-png.ts'
import { pagesToPdf } from './pages-to-pdf.ts'

const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
const font = { family: 'Arial Narrow', bold: false, italic: false }
const instructions = drawText(layoutText([plainParagraph([{ text: 'Net revenue 1,234.5', font, size: 24, colour: '#000000' }])], { frame: { x: 10, y: 10, width: 280, height: 40 }, wrap: false }, fonts))
const pages: Pages = { count: 1, page: () => ({ title: 'One', width: 300, height: 60, instructions, notExact: [] }), media: () => undefined }

describe('text in Arial Narrow', () => {
  it('S16 is as wide as in Office, which draws it at 82 percent of Arial', () => {
    const text = 'Net revenue 1,234.5'
    expect(fonts.width(text, font) / fonts.width(text, { ...font, family: 'Arial' })).toBeCloseTo(0.82, 3)
    expect(fonts.note('Arial Narrow')).toBeUndefined()
  })
  it('S16 is written and drawn without a fault', async () => {
    const pdf = await pagesToPdf(pages, fonts, { title: 'One', made: new Date('2026-12-19T00:00:00Z') }), png = await pageToPng(pages, 0, 2, fonts)
    expect(new TextDecoder('latin1').decode(pdf.bytes.slice(0, 5))).toBe('%PDF-')
    expect(png?.bytes.length).toBeGreaterThan(1000)
  })
})
