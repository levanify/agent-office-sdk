import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { loadFonts, type FontBook } from '../fonts/font-book.ts'
import type { Instruction } from '../model/drawing.ts'
import { readMetafile, type MetafileDrawing } from './read-metafile.ts'

type Number32 = (view: DataView<ArrayBuffer>, at: number, n: number) => void
const wide: Number32 = (view, at, n) => { view.setInt32(at, n, true) }, real: Number32 = (view, at, n) => { view.setFloat32(at, n, true) }
function packed(size: 2 | 4, put: Number32, numbers: readonly number[]): Uint8Array<ArrayBuffer> {
  const bytes = new Uint8Array(numbers.length * size), view = new DataView(bytes.buffer)
  numbers.forEach((n, i) => { put(view, i * size, n) })
  return bytes
}
const longs = (...numbers: readonly number[]): Uint8Array<ArrayBuffer> => packed(4, wide, numbers), reals = (...numbers: readonly number[]): Uint8Array<ArrayBuffer> => packed(4, real, numbers)
const shorts = (...numbers: readonly number[]): Uint8Array<ArrayBuffer> => packed(2, (view, at, n) => { view.setInt16(at, n, true) }, numbers)
const joined = (...parts: readonly Uint8Array[]): Uint8Array<ArrayBuffer> => { const all = new Uint8Array(parts.reduce((sum, p) => sum + p.length, 0)); let at = 0; for (const part of parts) { all.set(part, at); at += part.length } return all }
const evenly = (bytes: Uint8Array): Uint8Array => joined(bytes, new Uint8Array((4 - bytes.length % 4) % 4))
const record = (kind: number, ...parts: readonly Uint8Array[]): Uint8Array => { const data = evenly(joined(...parts)); return joined(longs(kind, data.length + 8), data) }
const emf = (...records: readonly Uint8Array[]): Uint8Array => {
  const body = joined(...records, record(14, longs(0, 0, 20))), head = longs(0, 0, 99, 99, 0, 0, 2500, 2500, 0x464d4520, 0x10000, body.length + 88, records.length + 2, 1, 0, 0, 0, 1000, 1000, 250, 250)
  return joined(longs(1, 88), head, body)
}
const fill = (handle: number, colour: number): readonly Uint8Array[] => [record(39, longs(handle, 0, colour, 0)), record(37, longs(handle)), record(37, longs(-2147483640))]
const box = (...edges: readonly number[]): Uint8Array => record(43, longs(...edges))
const words = (text: string, x: number, y: number, steps: readonly number[]): Uint8Array => record(84, longs(0, 0, 99, 99, 1), reals(1, 1), longs(x, y, text.length, 76, 0, 0, 0, 0, 0, 76 + Math.ceil(text.length / 2) * 4), evenly(shorts(...Array.from(text, (c) => c.charCodeAt(0)))), longs(...steps))
const plus = (...parts: readonly Uint8Array[]): Uint8Array => { const data = joined(...parts); return record(70, longs(data.length + 4, 0x2b464d45), data) }
const plusRecord = (kind: number, flags: number, ...parts: readonly Uint8Array[]): Uint8Array => { const data = joined(...parts); return joined(shorts(kind, flags), longs(data.length + 12, data.length), data) }
const plusStart = (dual: boolean): Uint8Array => plusRecord(0x4001, dual ? 1 : 0, longs(-608169982, 0, 96, 96))
const plusBox = (colour: number, ...edges: readonly number[]): Uint8Array => plusRecord(0x400a, 0x8000 | 0, longs(colour | 0, 1), reals(...edges))
const wmfRecord = (kind: number, ...numbers: readonly number[]): Uint8Array => joined(longs(numbers.length + 3), shorts(kind, ...numbers))
function wmf(...records: readonly Uint8Array[]): Uint8Array {
  const body = joined(...records, wmfRecord(0)), place = [0x9ac6cdd7 & 0xffff, 0x9ac6cdd7 >>> 16, 0, 0, 0, 100, 200, 100, 0, 0]
  return joined(shorts(...place, place.reduce((sum, n) => sum ^ n, 0)), shorts(1, 9, 0x300), longs((body.length + 18) / 2), shorts(4), longs(20), shorts(0), body)
}
const flat = (marks: readonly Instruction[]): readonly Instruction[] => marks.flatMap((mark) => (mark.kind === 'clip' || mark.kind === 'group' ? [mark, ...flat(mark.inside)] : [mark]))

describe('old Windows pictures', () => {
  let fonts: FontBook
  beforeAll(async () => { fonts = await loadFonts((file) => readFile(new URL(`../../fonts/${file}`, import.meta.url))) })
  const read = (bytes: Uint8Array): MetafileDrawing => readMetafile(bytes, { fonts, decode: (letters, encoding) => new TextDecoder(encoding).decode(letters) }) ?? { width: 0, height: 0, marks: [], inside: new Map(), families: [], notes: ['not a metafile'] }
  const fills = (bytes: Uint8Array): readonly string[] => flat(read(bytes).marks).flatMap((mark) => (mark.kind === 'path' && mark.fill?.kind === 'solid' ? [`${mark.fill.colour} ${mark.path}`] : []))

  describe('EMF', () => {
    it('D05 draws a box in its colour, at its place and in the size that the file says', () => {
      const drawn = read(emf(...fill(1, 0x0000ff), box(0, 0, 50, 50)))
      expect([Math.round(drawn.width * 100) / 100, Math.round(drawn.height * 100) / 100]).toEqual([70.87, 70.87])
      expect(fills(emf(...fill(1, 0x0000ff), box(0, 0, 50, 50)))[0]).toMatch(/^#FF0000 M0 0H3[45]/)
      expect(drawn.notes).toEqual([])
    })
    it('D05 goes back to the look that was saved', () => {
      const colours = fills(emf(...fill(1, 0x0000ff), record(33), ...fill(2, 0x00ff00), box(0, 0, 10, 10), record(34, longs(-1)), box(20, 0, 30, 10))).map((f) => f.slice(0, 7))
      expect(colours).toEqual(['#00FF00', '#FF0000'])
    })
    it('D05 follows the measure of the window and a turned world', () => {
      const [moved = ''] = fills(emf(record(17, longs(8)), record(9, longs(1000, 1000)), record(11, longs(100, 100)), ...fill(1, 0), box(500, 500, 1000, 1000))), [turned = ''] = fills(emf(record(35, reals(0, 1, -1, 0, 50, 0)), ...fill(1, 0), box(0, 0, 20, 40)))
      expect(moved).toMatch(/M35\.4/)
      expect(turned).toMatch(/35\.4/)
    })
    it('D05 cuts what lies outside the clip', () => {
      const clip = flat(read(emf(record(30, longs(10, 10, 20, 20)), ...fill(1, 0xff), box(0, 0, 50, 50))).marks).find((mark) => mark.kind === 'clip')
      expect(clip?.kind === 'clip' ? clip.path : '').toMatch(/^M7\.0\d+ 7\.0\d+H14\.1/)
    })
    it('D05 keeps words as words and puts every letter where the file puts it', () => {
      const [mark] = flat(read(emf(record(22, longs(24)), words('ABC', 10, 40, [20, 30, 10]))).marks).filter((one) => one.kind === 'glyphs')
      expect(mark?.kind === 'glyphs' ? mark.text : '').toBe('ABC')
      const at = mark?.kind === 'glyphs' ? mark.glyphs.map((g) => Math.round(g.x / 0.7087)) : []
      expect([(at[1] ?? 0) - (at[0] ?? 0), (at[2] ?? 0) - (at[1] ?? 0)]).toEqual([20, 30])
    })
    it('D10 draws a bitmap that is kept in the metafile', () => {
      const info = joined(longs(40, 2, 2), shorts(1, 24), longs(0, 16, 0, 0, 0, 0)), bits = Uint8Array.from([0, 0, 255, 0, 255, 0, 0, 0, 255, 0, 0, 255, 255, 255, 0, 0])
      const drawn = read(emf(record(81, longs(0, 0, 99, 99, 0, 0, 0, 0, 2, 2, 80, 40, 120, 16, 0, 0x00cc0020, 100, 100), info, bits))), [picture] = [...drawn.inside.values()]
      expect(picture?.kind === 'pixels' ? Array.from(picture.pixels.data.subarray(0, 8)) : []).toEqual([0, 0, 255, 255, 255, 255, 255, 255])
      expect(flat(drawn.marks).filter((mark) => mark.kind === 'picture')).toHaveLength(1)
    })
  })
  describe('EMF+', () => {
    it('D05 draws one of the two drawings that a file for old and new programs holds', () => {
      expect(fills(emf(plus(plusStart(true), plusBox(0xff0000ff, 10, 10, 20, 20)), ...fill(1, 0x0000ff), box(10, 10, 30, 30), plus(plusRecord(0x4002, 0)))).map((f) => f.slice(0, 7))).toEqual(['#0000FF'])
    })
    it('D05 keeps colours that let the ground show through', () => {
      const [mark] = flat(read(emf(plus(plusStart(false), plusBox(0x80ff0000, 0, 0, 50, 50), plusRecord(0x4002, 0)))).marks).filter((one) => one.kind === 'path')
      expect(mark?.kind === 'path' && mark.fill?.kind === 'solid' ? [mark.fill.colour, Math.round((mark.fill.opacity ?? 1) * 100)] : []).toEqual(['#FF0000', 50])
    })
  })
  describe('WMF', () => {
    it('D05 draws a polygon in the size that its first record says', () => {
      const bytes = wmf(wmfRecord(0x20b, 0, 0), wmfRecord(0x20c, 200, 100), wmfRecord(0x2fc, 0, 0x00ff, 0, 0), wmfRecord(0x12d, 0), wmfRecord(0x2fa, 5, 0, 0, 0, 0), wmfRecord(0x12d, 1), wmfRecord(0x324, 3, 0, 0, 100, 0, 0, 200)), drawn = read(bytes)
      expect([drawn.width, drawn.height]).toEqual([72, 144])
      expect(fills(bytes)).toEqual(['#FF0000 M0 0L72 0L0 144Z'])
    })
  })
  describe('broken files', () => {
    const whole = emf(plus(plusStart(false), plusBox(0xff0000ff, 10, 10, 20, 20)), ...fill(1, 0xff), box(0, 0, 50, 50), words('ABC', 10, 40, [20, 30, 10]), record(30, longs(10, 10, 20, 20)))
    it('D05 never fails and always ends, however a file is damaged', () => {
      let seed = 7
      const any = (below: number): number => { seed = (Math.imul(seed, 1103515245) + 12345) >>> 0; return Math.floor((seed >>> 8) / 16777216 * below) }, sizes: number[] = []
      for (let i = 0; i < 4000; i++) {
        const bytes = whole.slice(0, i % 5 === 0 ? any(whole.length) : whole.length), view = new DataView(bytes.buffer)
        for (let n = any(8); n > 0 && bytes.length > 8; n--) view.setUint32(any(bytes.length / 4 - 1) * 4, [0, 1, 0xffffffff, 0x7fffffff, 0x7fc00000, any(1 << 24)][any(6)] ?? 0, true)
        sizes.push(JSON.stringify(read(bytes).marks).length)
      }
      expect(Math.max(...sizes)).toBeLessThan(100_000)
    })
    it('D05 says that a drawing is cut off, and does not show it as whole', () => {
      expect(read(whole.slice(0, whole.length - 60)).notes.length).toBeGreaterThan(0)
      expect(readMetafile(Uint8Array.from([1, 2, 3]), { fonts, decode: () => '' })).toBeUndefined()
    })
  })
})
