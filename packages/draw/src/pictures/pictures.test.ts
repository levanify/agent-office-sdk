import { element, readXml } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import type { Recolouring } from '../model/drawing.ts'
import { oldPictures } from './old-drawing.ts'
import { readDib } from './read-dib.ts'
import { pictureLook } from './read-recolour.ts'
import { readTiff } from './read-tiff.ts'
import { recolour, recolouredInk } from './recolour.ts'

const after = (colour: readonly number[], ...changes: readonly Recolouring[]): readonly number[] => { const data = new Uint8ClampedArray(colour); recolour(data, changes); return [...data] }
function bytesOf(size: 2 | 4, ...numbers: readonly number[]): readonly number[] {
  const view = new DataView(new ArrayBuffer(numbers.length * size))
  numbers.forEach((n, i) => { if (size === 2) view.setUint16(i * 2, n, true); else view.setInt32(i * 4, n, true) })
  return [...new Uint8Array(view.buffer)]
}

describe('recoloured pictures', () => {
  it('D10 turns a picture into two colours, grey, or black and white', () => {
    expect([after([0, 0, 0, 255], { kind: 'two_tones', dark: '#102030', light: '#FFFFFF' }), after([255, 255, 255, 255], { kind: 'two_tones', dark: '#102030', light: '#E0E0FF' })]).toEqual([[16, 32, 48, 255], [224, 224, 255, 255]])
    expect(after([255, 0, 0, 255, 0, 255, 0, 255], { kind: 'grey' })).toEqual([76, 76, 76, 255, 150, 150, 150, 255])
    expect(after([100, 100, 100, 255, 200, 200, 200, 90], { kind: 'black_and_white', from: 0.5 })).toEqual([0, 0, 0, 255, 255, 255, 255, 90])
  })
  it('D10 makes one colour see-through, and leaves the others', () => {
    expect(after([255, 255, 255, 255, 250, 0, 0, 255], { kind: 'replaced', colour: '#FFFFFF', to: '#FFFFFF', opacity: 0 })).toEqual([255, 255, 255, 0, 250, 0, 0, 255])
  })
  it('D10 changes light and contrast, and gives lines in a metafile the same colour as pixels', () => {
    const changes: readonly Recolouring[] = [{ kind: 'light', bright: 0.4, contrast: -0.2 }, { kind: 'two_tones', dark: '#200000', light: '#FFFFE0' }], [r = 0, g = 0, b = 0] = after([60, 120, 180, 255], ...changes)
    expect(recolouredInk(changes)('#3C78B4').colour).toBe(`#${[r, g, b].map((n) => n.toString(16).padStart(2, '0')).join('').toUpperCase()}`)
    expect(after([128, 128, 128, 255], { kind: 'light', bright: 0.5, contrast: 0 })[0]).toBeGreaterThan(200)
  })
  it('D05 reads what the file asks for, and says what it does not do', () => {
    const ink = (holder: ReturnType<typeof element>): { readonly colour: string; readonly opacity: number } => ({ colour: `#${String(JSON.stringify(holder)).match(/"val":"(\w{6})"/)?.[1] ?? ''}`, opacity: 1 })
    const look = pictureLook(readXml('<a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:duotone><a:srgbClr val="111111"/><a:srgbClr val="EEEEEE"/></a:duotone><a:alphaModFix amt="40000"/><a:blur rad="5"/></a:blip>'), ink)
    expect(look).toEqual({ recolour: [{ kind: 'two_tones', dark: '#111111', light: '#EEEEEE' }], opacity: 0.4, notes: ['A blurred picture is drawn sharp'] })
  })
})
describe('bitmaps of old kinds', () => {
  const head = (width: number, height: number, bits: number, packing: number, colours: number): readonly number[] => [...bytesOf(4, 40, width, height), ...bytesOf(2, 1, bits), ...bytesOf(4, packing, 0, 0, 0, colours, 0)]
  const pixelsOf = (...bytes: readonly (readonly number[])[]): readonly number[] => { const read = readDib(Uint8Array.from(bytes.flat()), () => true); return read?.kind === 'pixels' ? [...read.pixels.data] : [] }
  const red = [255, 0, 0, 255], blue = [0, 0, 255, 255], table = [0, 0, 255, 0, 255, 0, 0, 0]
  it('D10 reads pixels of 1, 4, 8, 16 and 24 bits', () => {
    expect(pixelsOf(head(2, 1, 1, 0, 2), table, [0x40, 0, 0, 0])).toEqual([...red, ...blue])
    expect(pixelsOf(head(2, 1, 4, 0, 2), table, [0x10, 0, 0, 0])).toEqual([...blue, ...red])
    expect(pixelsOf(head(2, 1, 8, 0, 2), table, [0, 1, 0, 0])).toEqual([...red, ...blue])
    expect(pixelsOf(head(2, 1, 16, 0, 0), bytesOf(2, 0x7c00, 0x1f))).toEqual([...red, ...blue])
    expect(pixelsOf(head(1, -2, 24, 0, 0), [0, 0, 255, 0, 255, 0, 0, 0])).toEqual([...red, ...blue])
  })
  it('D10 reads runs of equal pixels, and refuses a size that no file can hold', () => {
    expect(pixelsOf(head(4, 1, 8, 1, 2), table, [3, 0, 1, 1, 0, 1])).toEqual([...red, ...red, ...red, ...blue])
    expect(pixelsOf(head(60_000, 60_000, 24, 0, 0), [1, 2, 3])).toEqual([])
  })
})
describe('TIFF pictures', () => {
  const tiff = (tags: readonly (readonly [number, number])[], data: readonly number[]): Uint8Array => Uint8Array.from([0x49, 0x49, 42, 0, ...bytesOf(4, 8), ...bytesOf(2, tags.length + 1), ...[...tags, [273, 14 + (tags.length + 1) * 12] as const].flatMap(([tag, value]) => [...bytesOf(2, tag, 4), ...bytesOf(4, 1, value)]), 0, 0, 0, 0, ...data])
  const tags = (packing: number, size: number, turn = 1): readonly (readonly [number, number])[] => [[256, 2], [257, 1], [258, 8], [259, packing], [262, 2], [274, turn], [277, 3], [278, 1], [279, size]]
  const shown = (bytes: Uint8Array): readonly number[] => { const read = readTiff(bytes); return read.kind === 'pixels' ? [read.pixels.width, read.pixels.height, ...read.pixels.data] : [] }
  it('D10 reads pictures without packing and with packed runs', () => {
    expect(shown(tiff(tags(1, 6), [255, 0, 0, 0, 0, 255]))).toEqual([2, 1, 255, 0, 0, 255, 0, 0, 255, 255])
    expect(shown(tiff(tags(32_773, 6), [0, 255, 253, 0, 0, 255]))).toEqual([2, 1, 255, 0, 0, 255, 0, 0, 255, 255])
  })
  it('D10 follows the turn that is stored in the picture', () => {
    expect(shown(tiff(tags(1, 6, 6), [255, 0, 0, 0, 0, 255]))).toEqual([1, 2, 255, 0, 0, 255, 0, 0, 255, 255])
  })
  it('D05 refuses a rare kind with a reason', () => {
    expect(readTiff(tiff(tags(7, 6), [1, 2, 3]))).toMatchObject({ kind: 'refused', why: 'A TIFF picture that is packed in a rare way is not drawn' })
  })
})
it('D10 finds the pictures of embedded objects in an old drawing', () => {
  const text = `<xml><v:shapetype id="_t"/><v:shape id="_x0000_s1025" style='a:b'><v:imagedata o:relid="rId1" cropleft="6554f"/><x:ClientData ObjectType="Pict"><x:Anchor>\n 1, 2, 3, 4, 5, 6, 7, 8</x:Anchor></x:ClientData></v:shape><v:shape id="_x0000_s1026"><v:fill/></v:shape></xml>`, [found, second] = oldPictures(text)
  expect([found?.shape, found?.relation, found?.anchor, Math.round((found?.crop?.left ?? 0) * 100)]).toEqual(['_x0000_s1025', 'rId1', [1, 2, 3, 4, 5, 6, 7, 8], 10])
  expect(second).toBeUndefined()
})
