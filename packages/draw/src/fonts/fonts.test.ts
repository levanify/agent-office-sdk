import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { fontFiles } from './font-files.data.ts'
import { loadFonts, type FontBook } from './font-book.ts'
import { digitWidth } from './stand-in.ts'

let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts((file) => readFile(new URL(`../../fonts/${file}`, import.meta.url))) })
const plain = (family: string): { readonly family: string; readonly bold: boolean; readonly italic: boolean } => ({ family, bold: false, italic: false })

describe('the fonts that come with us', () => {
  it('D01 measures Arial, Times New Roman, Courier New, Calibri and Cambria as wide as the fonts they stand in for', () => {
    const digits = ['Arial', 'Times New Roman', 'Courier New', 'Calibri', 'Cambria'].map((family) => Math.round(fonts.width('0', plain(family)) * 2048))
    expect(digits).toEqual([1139, 1024, 1229, 1038, 1135])
  })
  it('D05 says when a font is only like the one asked for, and is silent when the widths are the same', () => {
    expect(fonts.note('Arial')).toBeUndefined()
    expect(fonts.note('A Font Nobody Has')).toContain('A Font Nobody Has')
  })
  it('D01 has a bold and a slanted face for every family it names', () => {
    for (const { family } of fontFiles) expect(`${family} ${fonts.face({ family, bold: true, italic: true }).key.family}`).not.toContain('undefined')
    expect(fonts.width('Wide', { ...plain('Arial'), bold: true })).toBeGreaterThan(fonts.width('Wide', plain('Arial')))
  })
  it('D05 finds letters that the font lacks in another one, and names those that no font has', () => {
    const pieces = fonts.shape('a→日', plain('Arial'), { rightToLeft: false, kerning: false })
    expect(pieces.map((p) => p.missing).join('')).toBe('日')
  })
  it('S17 knows the width of a digit without opening a font, and it is the width that the font has', () => {
    const named = [...fontFiles, ...['Aptos Narrow', 'Cambria', 'A Font Nobody Has', 'Verdana'].flatMap((family) => [plain(family), { ...plain(family), bold: true, italic: true }])]
    for (const { family, bold, italic } of named) expect(digitWidth({ family, bold, italic }), family).toBeCloseTo(fonts.width('0', { family, bold, italic }), 9)
  })
})
