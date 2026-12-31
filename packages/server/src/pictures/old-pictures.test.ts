import { Effect } from 'effect'
import { readFile } from 'node:fs/promises'
import { createCanvas, loadImage } from '@napi-rs/canvas'
import { loadFonts, type FontBook, type Instruction, type Pages } from '@office/draw'
import { beforeAll, describe, expect, it } from 'vitest'
import { pagesToPdf } from './pages-to-pdf.ts'
import { pageToPng } from './page-to-png.ts'

const longs = (...numbers: readonly number[]): Buffer => {
  const out = Buffer.alloc(numbers.length * 4)
  numbers.forEach((n, i) => {
    out.writeInt32LE(n, i * 4)
  })
  return out
}
const record = (kind: number, ...data: readonly Buffer[]): Buffer => {
  const all = Buffer.concat(data)
  return Buffer.concat([longs(kind, all.length + 8), all])
}
function metafile(): Buffer {
  const word = Buffer.from('Net debt\0\0', 'utf16le'),
    text = record(
      84,
      longs(0, 0, 99, 99, 1, 0x3f800000, 0x3f800000, 10, 60, 8, 76, 0, 0, 0, 0, 0, 96),
      word,
      ...Array.from({ length: 8 }, () => longs(8)),
    )
  const body = Buffer.concat([
    record(39, longs(1, 0, 0x0000ff, 0)),
    record(37, longs(1)),
    record(37, longs(-2147483640)),
    record(43, longs(0, 0, 50, 50)),
    text,
    record(14, longs(0, 0, 20)),
  ])
  return Buffer.concat([
    longs(
      1,
      88,
      0,
      0,
      99,
      99,
      0,
      0,
      2500,
      2500,
      0x464d4520,
      0x10000,
      body.length + 88,
      7,
      2,
      0,
      0,
      0,
      1000,
      1000,
      250,
      250,
    ),
    body,
  ])
}
function halves(): Buffer {
  const canvas = createCanvas(40, 20),
    context = canvas.getContext('2d')
  context.fillStyle = '#FF0000'
  context.fillRect(0, 0, 20, 20)
  context.fillStyle = '#FFFFFF'
  context.fillRect(20, 0, 20, 20)
  return canvas.toBuffer('image/png')
}
async function turnedPhoto(): Promise<Buffer> {
  const canvas = createCanvas(40, 20)
  canvas.getContext('2d').drawImage(await loadImage(halves()), 0, 0)
  const photo = canvas.toBuffer('image/jpeg'),
    about = Buffer.concat([
      Buffer.from([0xff, 0xe1, 0, 34]),
      Buffer.from('Exif\0\0', 'latin1'),
      Buffer.from([0x4d, 0x4d, 0, 42, 0, 0, 0, 8, 0, 1, 1, 0x12, 0, 3, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0]),
    ])
  return Buffer.concat([photo.subarray(0, 2), about, photo.subarray(2)])
}
function damagedPng(): Buffer {
  const canvas = createCanvas(40, 20),
    context = canvas.getContext('2d')
  context.fillStyle = 'rgba(0, 0, 255, 0.5)'
  context.fillRect(0, 0, 30, 20)
  const bytes = canvas.toBuffer('image/png'),
    at = bytes.indexOf('IDAT') + 4
  bytes.fill(0xff, at + 4, at + 12)
  return bytes
}

describe('pictures of old kinds on a page', () => {
  let fonts: FontBook, photo: Buffer
  beforeAll(async () => {
    fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
    photo = await turnedPhoto()
  })
  const pagesOf = (...instructions: readonly Instruction[]): Pages => ({
    count: 1,
    page: () => ({ title: '', width: 200, height: 100, instructions, notExact: [] }),
    media: (name) => {
      const bytes =
        name === 'old.emf'
          ? metafile()
          : name === 'halves.png'
            ? halves()
            : name === 'photo.jpg'
              ? photo
              : name === 'damaged.png'
                ? damagedPng()
                : undefined
      return bytes === undefined ? undefined : { bytes, type: '' }
    },
  })
  async function seen(...instructions: readonly Instruction[]): Promise<(x: number, y: number) => readonly number[]> {
    const made = await Effect.runPromise(pageToPng(pagesOf(...instructions), 0, 2, fonts)),
      picture = await loadImage(made?.bytes ?? Buffer.alloc(0)),
      canvas = createCanvas(400, 200),
      context = canvas.getContext('2d')
    context.drawImage(picture, 0, 0)
    return (x, y) => [...context.getImageData(x * 2, y * 2, 1, 1).data].slice(0, 3).map((n) => Math.round(n / 17) * 17)
  }
  const pdf = async (
    ...instructions: readonly Instruction[]
  ): Promise<{ readonly text: string; readonly notExact: readonly string[] }> => {
    const { bytes, notExact } = await Effect.runPromise(
      pagesToPdf(pagesOf(...instructions), fonts, { title: 'x', made: new Date(0) }),
    )
    return { text: Buffer.from(bytes).toString('latin1'), notExact }
  }
  const white = [255, 255, 255],
    red = [255, 0, 0],
    frame = { x: 0, y: 0, width: 100, height: 100 }

  it('D10 draws a metafile at its place, and a part of it that is cut', async () => {
    const at = await seen({ kind: 'picture', media: 'old.emf', frame }),
      cut = await seen({
        kind: 'picture',
        media: 'old.emf',
        frame,
        crop: { left: 0.25, top: 0.25, right: 0.25, bottom: 0.25 },
      })
    expect([at(25, 25), at(75, 25), cut(25, 25), cut(60, 25)]).toEqual([red, white, red, white])
  })
  it('T14 keeps a metafile in a PDF as lines and words, not as a picture', async () => {
    const { text } = await pdf({ kind: 'picture', media: 'old.emf', frame })
    expect(text).not.toContain('/Subtype /Image')
    expect(text.match(/\/FontFile2/g)).toHaveLength(1)
  })
  it('D10 recolours pixels and the lines of a metafile in the same way', async () => {
    const recolour = [{ kind: 'two_tones', dark: '#000000', light: '#00FF00' }] as const,
      at = await seen(
        { kind: 'picture', media: 'old.emf', frame, recolour },
        { kind: 'picture', media: 'halves.png', frame: { ...frame, x: 100 }, recolour },
      )
    expect(at(25, 25)).toEqual(at(125, 25))
    expect(at(175, 25)).toEqual([0, 255, 0])
  })
  it('D10 repeats a picture over a filled area, and mirrors every second one', async () => {
    const area = { x: 10, y: 10, width: 160, height: 40 },
      tile = { x: 10, y: 10, width: 40, height: 20 },
      plain = await seen({ kind: 'picture', media: 'halves.png', frame: area, tile: { frame: tile } }),
      mirrored = await seen({ kind: 'picture', media: 'halves.png', frame: area, tile: { frame: tile, flip: 'x' } })
    expect([plain(15, 15), plain(45, 15), plain(55, 35), plain(5, 15)]).toEqual([red, white, red, white])
    expect([mirrored(15, 15), mirrored(55, 15), mirrored(85, 15), mirrored(95, 35)]).toEqual([red, white, red, red])
  })
  it('D10 follows the turn that a camera stores in a photo', async () => {
    const at = await seen({ kind: 'picture', media: 'photo.jpg', frame: { x: 0, y: 0, width: 50, height: 100 } })
    expect(at(25, 25)).not.toEqual(white)
    expect(at(25, 75)).toEqual(white)
    expect(at(10, 25)).toEqual(at(40, 25))
  })
  it('T14 finishes a PDF with a damaged picture, and says that the picture is missing', async () => {
    const { text, notExact } = await pdf(
      { kind: 'picture', media: 'damaged.png', frame },
      { kind: 'path', path: 'M0 0H10V10H0Z', fill: { kind: 'solid', colour: '#000000' } },
    )
    expect(text.trimEnd().endsWith('%%EOF')).toBe(true)
    expect(notExact).toEqual(['A damaged picture is left out of the PDF'])
  })
})
