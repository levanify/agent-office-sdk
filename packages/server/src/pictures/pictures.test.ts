import { Effect } from 'effect'
import { readFile } from 'node:fs/promises'
import { inflateSync } from 'node:zlib'
import { createCanvas, loadImage } from '@napi-rs/canvas'
import {
  drawText,
  layoutText,
  loadFonts,
  plainParagraph,
  turned,
  type FontBook,
  type Instruction,
  type Pages,
  type TextRun,
} from '@office/draw'
import { beforeAll, describe, expect, it } from 'vitest'
import { pagesToPdf } from './pages-to-pdf.ts'
import { pageToPng } from './page-to-png.ts'
import { picturePainter } from './painter.ts'

describe('pictures and PDFs', () => {
  const folder = new URL('../../../draw/fonts/', import.meta.url)
  let fonts: FontBook
  beforeAll(async () => {
    fonts = await loadFonts((file) => readFile(new URL(file, folder)))
  })
  const words = (
    text: string,
    more: Partial<TextRun> = {},
    at: { readonly x?: number; readonly y?: number; readonly rightToLeft?: boolean } = {},
  ): readonly Instruction[] =>
    drawText(
      layoutText(
        [
          plainParagraph(
            [{ text, font: { family: 'Arial', bold: false, italic: false }, size: 20, colour: '#000000', ...more }],
            { rightToLeft: at.rightToLeft ?? false },
          ),
        ],
        { frame: { x: at.x ?? 10, y: at.y ?? 10, width: 260, height: 60 }, wrap: true, anchor: 'top' },
        fonts,
      ),
    )
  function dotted(): Uint8Array {
    const canvas = createCanvas(20, 20),
      context = canvas.getContext('2d')
    context.fillStyle = '#00AA00'
    context.fillRect(0, 0, 20, 20)
    return canvas.toBuffer('image/png')
  }
  const pagesOf = (...pages: readonly (readonly Instruction[])[]): Pages => ({
    count: pages.length,
    page: (i) => {
      const instructions = pages[i]
      return instructions === undefined
        ? undefined
        : { title: `Page ${i + 1}`, width: 300, height: 100, instructions, notExact: [] }
    },
    media: (path) =>
      path === 'green.png'
        ? { bytes: dotted(), type: 'image/png' }
        : path === 'broken.emf'
          ? { bytes: new Uint8Array([1, 2, 3]), type: 'image/x-emf' }
          : undefined,
  })
  async function pdfOf(
    pages: Pages,
  ): Promise<{ readonly file: string; readonly streams: readonly string[]; readonly notExact: readonly string[] }> {
    const { bytes, notExact } = await Effect.runPromise(
        pagesToPdf(pages, fonts, { title: 'Überblick', made: new Date(0) }),
      ),
      file = Buffer.from(bytes),
      text = file.toString('latin1'),
      streams: string[] = []
    for (const m of text.matchAll(/\/Length (\d+)[^>]*>>\s*stream\r?\n/g)) {
      const from = m.index + m[0].length,
        data = file.subarray(from, from + Number(m[1]))
      streams.push(
        m[0].includes('FlateDecode') || data[0] === 0x78
          ? inflateSync(data).toString('latin1')
          : data.toString('latin1'),
      )
    }
    return { file: text, streams, notExact }
  }
  function textIn(streams: readonly string[]): string {
    const letters = new Map<string, string>(),
      [map = ''] = streams.filter((s) => s.includes('beginbfrange')),
      [page = ''] = streams.filter((s) => s.includes('] TJ'))
    for (const range of map.matchAll(/<([0-9a-f]+)> <[0-9a-f]+> \[([^\]]*)\]/g))
      [...(range[2] ?? '').matchAll(/<([0-9a-f ]+)>/g)].forEach((m, i) => {
        letters.set(
          (parseInt(range[1] ?? '0', 16) + i).toString(16).padStart(4, '0'),
          Buffer.from((m[1] ?? '').replaceAll(' ', ''), 'hex')
            .swap16()
            .toString('utf16le'),
        )
      })
    return [...page.matchAll(/<([0-9a-f]{4})>/g)].map((m) => letters.get(m[1] ?? '') ?? '?').join('')
  }
  async function pixels(pages: Pages, scale = 1): Promise<(x: number, y: number) => readonly number[]> {
    const made = await Effect.runPromise(pageToPng(pages, 0, scale, fonts))
    if (made === undefined) throw new Error('No page')
    const picture = await loadImage(made.bytes),
      canvas = createCanvas(picture.width, picture.height),
      context = canvas.getContext('2d')
    context.drawImage(picture, 0, 0)
    return (x, y) => [...context.getImageData(x * scale, y * scale, 1, 1).data].slice(0, 3)
  }

  describe('a page as a PDF', () => {
    it('T14 keeps the words as words, so that they can be searched and copied', async () => {
      const { streams } = await pdfOf(pagesOf(words('Überprüfung 50 € – ½')))
      expect(textIn(streams).trim()).toBe('Überprüfung 50 € – ½')
    })
    it('T14 starts every line where the canvas starts it', async () => {
      const drawn = words('Two lines of words that are too long for one line of this box'),
        starts = drawn.flatMap((i) => (i.kind === 'glyphs' ? [i.glyphs[0]] : [])),
        { streams } = await pdfOf(pagesOf(drawn)),
        page = streams.find((s) => s.includes('] TJ')) ?? ''
      const written = [...page.matchAll(/1 0 0 -1 ([\d.]+) ([\d.]+) Tm/g)].map((m) => [Number(m[1]), Number(m[2])])
      expect(written.length).toBeGreaterThan(1)
      expect(
        starts.every(
          (g) =>
            g === undefined || written.some(([x = 0, y = 0]) => Math.abs(x - g.x) < 0.01 && Math.abs(y - g.y) < 0.01),
        ),
      ).toBe(true)
    })
    it('T14 carries its own fonts, only the letters it uses, and its title', async () => {
      const { file } = await pdfOf(
        pagesOf(words('Plan'), words('Plan', { font: { family: 'Arial', bold: true, italic: false } })),
      )
      expect(file.match(/\/FontFile2/g)).toHaveLength(2)
      expect(file.length).toBeLessThan(60_000)
      expect(file.match(/\/Type \/Page\b/g)).toHaveLength(2)
    })
    it('T14 follows safe links, also inside a moved group, and no others', async () => {
      const link = (to: string): Instruction => ({ kind: 'link', frame: { x: 10, y: 10, width: 50, height: 20 }, to }),
        { file } = await pdfOf(
          pagesOf([
            {
              kind: 'group',
              matrix: [2, 0, 0, 2, 5, 5],
              inside: [link('https://example.com/a'), link('javascript:alert(1)'), link('file:///etc/hosts')],
            },
          ]),
        )
      expect(file.match(/\/S \/URI/g)).toHaveLength(1)
      expect(file).toContain('(https://example.com/a)')
      expect(file).toMatch(/\/Rect \[25 35 125 75\]/)
    })
    it('D10 says which pictures it could not read, instead of leaving a hole in silence', async () => {
      const at = { x: 0, y: 0, width: 20, height: 20 },
        { notExact, file } = await pdfOf(
          pagesOf([
            { kind: 'picture', media: 'green.png', frame: at },
            { kind: 'picture', media: 'broken.emf', frame: at },
          ]),
        )
      expect(notExact).toEqual(['The picture broken.emf cannot be read, and is left out'])
      expect(file.match(/\/Subtype \/Image/g)?.length).toBeGreaterThan(0)
    })
  })
  describe('a page as a picture', () => {
    it('D04 draws shapes, clips, turned groups and see-through colours', async () => {
      const square = (colour: string): Instruction => ({
        kind: 'path',
        path: 'M0 0H40V40H0Z',
        fill: { kind: 'solid', colour },
      })
      const at = await pixels(
        pagesOf([
          square('#FF0000'),
          {
            kind: 'clip',
            path: 'M100 0H120V40H100Z',
            inside: [{ kind: 'group', matrix: [1, 0, 0, 1, 100, 0], inside: [square('#0000FF')] }],
          },
          { kind: 'group', matrix: [1, 0, 0, 1, 200, 0], opacity: 0.5, inside: [square('#000000')] },
          {
            kind: 'group',
            matrix: turned(90, 60, 60),
            inside: [{ kind: 'path', path: 'M60 50H90V60H60Z', fill: { kind: 'solid', colour: '#00FF00' } }],
          },
        ]),
      )
      expect([at(20, 20), at(110, 20), at(130, 20), at(65, 75), at(75, 55)]).toEqual([
        [255, 0, 0],
        [0, 0, 255],
        [255, 255, 255],
        [0, 255, 0],
        [255, 255, 255],
      ])
      expect(Math.abs((at(220, 20)[0] ?? 0) - 128)).toBeLessThanOrEqual(1)
    })
    it('D10 shows a part of a picture that is cut', async () => {
      const at = await pixels(
        pagesOf([
          {
            kind: 'picture',
            media: 'green.png',
            frame: { x: 10, y: 10, width: 60, height: 60 },
            crop: { left: 0.25, top: 0, right: 0.25, bottom: 0 },
          },
        ]),
      )
      expect([at(40, 40), at(5, 40), at(75, 40)]).toEqual([
        [0, 170, 0],
        [255, 255, 255],
        [255, 255, 255],
      ])
    })
    it('T14 makes a sharper picture on request, and refuses a page that is not there', async () => {
      const pages = pagesOf(words('x')),
        painter = await Effect.runPromise(picturePainter(folder)),
        made = await Effect.runPromise(pageToPng(pages, 0, 3, fonts)),
        picture = await loadImage(made?.bytes ?? new Uint8Array())
      expect([picture.width, picture.height]).toEqual([900, 300])
      expect(await Effect.runPromise(painter.picture(pages, 4))).toMatchObject({ refused: 'invalid' })
      expect(await Effect.runPromise(painter.pdf(pagesOf(), 'x'))).toMatchObject({ refused: 'invalid' })
    })
  })
})
