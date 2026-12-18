import { readFile } from 'node:fs/promises'
import { describe, expect, it } from 'vitest'
import { fontsAsNeeded, loadFonts, type FontBook } from './font-book.ts'

const fromDisk = (file: string): Promise<Uint8Array> => readFile(new URL(`../../fonts/${file}`, import.meta.url))
const plain = (family: string) => ({ family, bold: false, italic: false })
async function counting(read = fromDisk): Promise<{ readonly fonts: FontBook; readonly asked: readonly string[] }> {
  const asked: string[] = []
  return { fonts: await fontsAsNeeded((file) => { asked.push(file); return read(file) }), asked }
}

describe('fonts that arrive when a file needs them', () => {
  it('U09 reads only the font that the text uses, and reads it once', async () => {
    const { fonts, asked } = await counting()
    await fonts.wantFor([{ key: plain('Courier New'), letters: 'Revenue 100' }])
    await fonts.wantFor([{ key: plain('Courier New'), letters: 'Costs' }])
    expect(asked).toHaveLength(1)
    expect(fonts.face(plain('Courier New')).key.family).toBe('Liberation Mono')
  })
  it('U09 reads another font for a letter that the first one lacks, before the first picture', async () => {
    const { fonts } = await counting(), all = await loadFonts(fromDisk)
    await fonts.wantFor([{ key: plain('Arial'), letters: 'Up ↗ by ✓' }])
    const shaped = (book: FontBook) => book.shape('Up ↗ by ✓', plain('Arial')).map(({ face, missing, glyphs }) => [face.key.family, missing, glyphs.map(({ id }) => id)])
    expect(shaped(fonts)).toEqual(shaped(all))
  })
  it('U09 measures with a font at hand, says when the right one is there, and measures the same as ever after', async () => {
    const { fonts } = await counting(), all = await loadFonts(fromDisk), words = 'Wide words iii WWW'
    await fonts.wantFor([{ key: plain('Arial'), letters: words }])
    const late = new Promise<void>((go) => { fonts.whenLate(go) }), first = fonts.width(words, plain('Courier New'))
    expect(first).toBe(all.width(words, plain('Arial')))
    await late
    expect(fonts.width(words, plain('Courier New'))).toBe(all.width(words, plain('Courier New')))
  })
  it('U08 asks again for a font that did not arrive, and shows the text in another one until then', async () => {
    let online = true
    const { fonts, asked } = await counting((file) => online ? fromDisk(file) : Promise.reject(new Error('No connection')))
    await fonts.wantFor([{ key: plain('Arial'), letters: 'a' }])
    online = false
    await fonts.wantFor([{ key: plain('Courier New'), letters: 'a' }])
    expect(fonts.width('iii', plain('Courier New'))).toBeGreaterThan(0)
    online = true
    await fonts.wantFor([{ key: plain('Courier New'), letters: 'a' }])
    expect(fonts.face(plain('Courier New')).key.family).toBe('Liberation Mono')
    expect(asked.filter((file) => file.includes('Mono')).length).toBeGreaterThan(1)
  })
  it('U08 says so when no font at all arrives', async () => {
    const { fonts } = await counting(() => Promise.reject(new Error('No connection')))
    await expect(fonts.wantFor([{ key: plain('Arial'), letters: 'a' }])).rejects.toBeInstanceOf(Error)
  })
})
