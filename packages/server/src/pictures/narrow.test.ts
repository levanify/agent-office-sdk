import { Effect } from 'effect'
import { loadImage } from '@napi-rs/canvas'
import { picturePainter } from './painter.ts'
import { readFile } from 'node:fs/promises'
import { describe, expect, it } from 'vitest'
import { drawText, layoutText, loadFonts, plainParagraph, type FontBook, type FontKey, type Pages } from '@office/draw'
import { pageToPng } from './page-to-png.ts'
import { pagesToPdf } from './pages-to-pdf.ts'

const text = 'Net revenue 1,234.5'
const shipped = (): Promise<FontBook> =>
  loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
const inFamily = (family: string): FontKey => ({ family, bold: false, italic: false })
function onePage(fonts: FontBook): Pages {
  const instructions = drawText(
    layoutText(
      [plainParagraph([{ text, font: inFamily('Arial Narrow'), size: 24, colour: '#000000' }])],
      { frame: { x: 10, y: 10, width: 280, height: 40 }, wrap: false, anchor: 'top' },
      fonts,
    ),
  )
  return {
    count: 1,
    page: () => ({ title: 'One', width: 300, height: 60, instructions, notExact: [] }),
    media: () => undefined,
  }
}

describe('text in Arial Narrow', () => {
  it('S16 is as wide as in Office, which draws it at 82 percent of Arial', async () => {
    const fonts = await shipped()
    expect(fonts.width(text, inFamily('Arial Narrow')) / fonts.width(text, inFamily('Arial'))).toBeCloseTo(0.82, 3)
    expect(fonts.note('Arial Narrow')).toBeUndefined()
  })
  it('S16 is written and drawn without a fault', async () => {
    const fonts = await shipped(),
      pages = onePage(fonts),
      pdf = await Effect.runPromise(pagesToPdf(pages, fonts, { title: 'One', made: new Date('2026-12-19T00:00:00Z') })),
      png = await Effect.runPromise(pageToPng(pages, 0, 2, fonts))
    expect(new TextDecoder('latin1').decode(pdf.bytes.slice(0, 5))).toBe('%PDF-')
    expect(png?.bytes.length).toBeGreaterThan(1000)
  })
})

it('R01 draws the same page as JPEG and PNG at two pixel widths', async () => {
  const fonts = await shipped(),
    pages = onePage(fonts),
    painter = await Effect.runPromise(picturePainter(new URL('../../../draw/fonts/', import.meta.url)))
  for (const format of ['png', 'jpeg'] as const)
    for (const width of [600, 1200]) {
      const made = await Effect.runPromise(painter.still(pages, 0, { format, width }))
      if ('refused' in made) throw new Error(made.message)
      const image = await loadImage(made.bytes)
      expect([image.width, image.height]).toEqual([width, width / 5])
      expect(made.bytes[0]).toBe(format === 'jpeg' ? 255 : 137)
    }
})
