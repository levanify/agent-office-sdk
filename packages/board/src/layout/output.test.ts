import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, type FontBook, type Instruction } from '@office/draw'
import { beforeAll, expect, test } from 'vitest'
import { boards } from '../public.ts'

let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts(file => readFile(new URL('../../../draw/fonts/' + file, import.meta.url))) })
function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function example() {
  let id = 0
  const session = boards.create('Output', { context: () => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-01-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) })
  value(session.edit([
    { edit: 'addFrame', label: 'A', x: 50, y: 20, width: 300, height: 200, clip: true },
    { edit: 'addFrame', label: 'B', x: 50, y: 20, width: 240, height: 100, clip: true },
    { edit: 'addFrame', label: 'C', x: 60, y: 30, width: 60, height: 40, clip: true },
    { edit: 'reparentFrame', id: 'b_3', parent: 'b_1' },
  ]))
  return session
}
function text(instructions: readonly Instruction[]): string {
  return instructions.map(step => step.kind === 'glyphs' ? step.text : step.kind === 'clip' || step.kind === 'group' ? text(step.inside) : '').join('')
}
const bounds = { x: 50, y: 20, width: 257, height: 129 }

test('F09 assembles a fractional PNG crop across tile seams without dropping alpha [cap:BO-45]', () => {
  expect(boards.raster).toBeTypeOf('function')
  const session = example(), before = session.save()
  const image = value(boards.raster(session.reader, { format: 'png', bounds, scale: 1.5 }, fonts))
  expect(image).toMatchObject({ width: 386, height: 194, format: 'png' })
  expect(image.pages.page(0)).toMatchObject({ width: 386, height: 194 })
  let tiles = 0
  const pixels = value(image.compose(({ x, y, width, height }) => {
    tiles++
    const tile = new Uint8Array(width * height * 4)
    for (let i = 0; i < width * height; i++) tile.set([(x + i % width) % 256, y + Math.floor(i / width), 99, 128], i * 4)
    return tile
  }))
  expect(tiles).toBeGreaterThan(1)
  expect(pixels.length).toBe(386 * 194 * 4)
  expect(pixels.slice(255 * 4, 257 * 4)).toEqual(new Uint8Array([255, 0, 99, 128, 0, 0, 99, 128]))
  expect(pixels.slice(-4)).toEqual(new Uint8Array([129, 193, 99, 128]))
  expect(session.save()).toEqual(before)
})

test('F09 composites JPEG pixels exactly once against an explicit background and retains quality [cap:BO-46]', () => {
  expect(boards.raster).toBeTypeOf('function')
  const image = value(boards.raster(example().reader, { format: 'jpeg', quality: 86, background: '#102030', bounds: { ...bounds, width: 3, height: 1 }, scale: 1 }, fonts))
  expect(image).toMatchObject({ width: 3, height: 1, quality: 86, format: 'jpeg' })
  const pixels = value(image.compose(() => new Uint8Array([100, 0, 0, 0, 255, 0, 128, 128, 100, 99, 12, 255])))
  expect([...pixels]).toEqual([16, 32, 48, 255, 136, 16, 88, 255, 100, 99, 12, 255])
})

test('A09 rejects excessive crops, invalid quality, incomplete tiles and wrong encoded output [cap:BO-45] [cap:BO-46]', () => {
  expect(boards.raster).toBeTypeOf('function')
  const session = example()
  expect(boards.raster(session.reader, { format: 'png', bounds, scale: 1000000 }, fonts)).toMatchObject({ refused: 'invalid' })
  expect(boards.raster(session.reader, { format: 'jpeg', bounds, scale: 1, quality: 101, background: '#000000' }, fonts)).toMatchObject({ refused: 'invalid' })
  const image = value(boards.raster(session.reader, { format: 'png', bounds, scale: 2 }, fonts))
  expect(image.compose(() => new Uint8Array(2))).toMatchObject({ refused: 'invalid' })
  expect(image.finish(new Uint8Array([1, 2]))).toMatchObject({ refused: 'invalid' })
})

test('F09 freezes ordered PDF pages with independent boxes and only selected descendants [cap:BO-48]', () => {
  expect(boards.pdf).toBeTypeOf('function')
  const session = example(), before = session.save()
  const output = value(boards.pdf(session.reader, ['b_2', 'b_1'], 0.75, fonts))
  expect(session.save()).toEqual(before)
  expect(output.pages.count).toBe(2)
  value(session.edit([{ edit: 'renameFrame', id: 'b_3', label: 'Changed' }]))
  const first = output.pages.page(0), second = output.pages.page(1)
  expect(first).toMatchObject({ title: 'B', width: 180, height: 75 })
  expect(second).toMatchObject({ title: 'A', width: 225, height: 150 })
  expect(text(first?.instructions ?? [])).toBe('B')
  expect(text(second?.instructions ?? [])).toBe('AC')
  expect(output.pages.page(2)).toBeUndefined()
  expect(output.finish({ count: 1, bytes: new Uint8Array(10) })).toMatchObject({ refused: 'invalid' })
})

test('A09 refuses duplicate, hidden and missing frame pages before PDF encoding [cap:BO-48]', () => {
  expect(boards.pdf).toBeTypeOf('function')
  const session = example()
  value(session.edit([{ edit: 'hideFrame', id: 'b_2', hidden: true }]))
  expect(boards.pdf(session.reader, ['b_1', 'b_1'], 1, fonts)).toMatchObject({ refused: 'invalid' })
  expect(boards.pdf(session.reader, ['b_1', 'b_2'], 1, fonts)).toMatchObject({ refused: 'not_allowed' })
  expect(boards.pdf(session.reader, ['b_5'], 1, fonts)).toMatchObject({ refused: 'not_allowed' })
})
