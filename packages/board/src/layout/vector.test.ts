import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, type FontBook } from '@office/draw'
import { everyElement, readXml, textOf, textOfBytes } from '@office/ooxml'
import { beforeAll, expect, test } from 'vitest'
import { board, boards, interact, vector, viewport, type BoardEdit } from '../public.ts'

let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts(file => readFile(new URL('../../../draw/fonts/' + file, import.meta.url))) })
function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const frame = { edit: 'addFrame', x: 100, y: 50, width: 140, height: 100, label: 'Plan', clip: true } satisfies BoardEdit
const style = { edit: 'styleFrame', id: 'b_1', preset: 'diamond', fill: '#ffdd00', colour: '#112233', size: 12, bold: true, italic: false } satisfies BoardEdit
const region = { x: 80, y: 30, width: 200, height: 150 }
function setup() {
  let id = 0
  const session = boards.create('Shapes', { context: () => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-04-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) })
  value(session.edit([frame, { ...frame, x: 1200, label: 'Outside' }]))
  return session
}

test('F09 exports clipped paths and literal XML-safe text in a local viewBox [cap:BO-47]', () => {
  expect(vector).toBeTypeOf('function')
  const session = setup()
  value(session.edit([{ edit: 'renameFrame', id: 'b_1', label: 'A < B & C' }]))
  const output = value(vector(session.reader, region, fonts))
  expect(output.rasterized).toEqual([])
  const svg = readXml(textOfBytes(output.bytes))
  expect(svg.attributes).toMatchObject({ width: '200', height: '150', viewBox: '0 0 200 150' })
  expect(textOf(svg)).toBe('A < B & C')
  const elements = [...everyElement(svg)]
  expect(elements.some(item => item.name === 'clipPath')).toBe(true)
  expect(elements.some(item => item.name === 'path')).toBe(true)
  expect(vector(session.reader, { ...region, width: 0 }, fonts)).toMatchObject({ refused: 'invalid' })
})

test('A01 centers a styled label through zoom and ignores empty diamond corners on hit [cap:BO-08] [cap:BO-11]', () => {
  expect(board.listed('styleFrame')?.role).toBe('editor')
  const session = setup()
  const before = session.save()
  value(session.edit([style]))
  const camera = value(viewport({ width: 1600, height: 1200, zoom: 10, center: { x: 170, y: 100 } }))
  const editor = interact(session, camera, 'local')
  expect(editor.drag({ space: 'pixel', x: 102, y: 102 })).toMatchObject({ refused: 'deleted' })
  expect(value(editor.drag({ space: 'pixel', x: 800, y: 600 })).id).toBe('b_1')
  value(session.edit([{ edit: 'renameFrame', id: 'b_1', label: 'Next' }]))
  const root = readXml(textOfBytes(value(vector(session.reader, region, fonts)).bytes))
  const text = [...everyElement(root)].find(node => node.name === 'text')
  expect(text?.attributes).toMatchObject({ 'font-weight': 'bold', fill: '#112233', x: '70', 'text-anchor': 'middle' })
  expect(textOf(root)).toBe('Next')
  value(session.undo())
  value(session.undo())
  expect(session.save()).toEqual(before)
  value(session.redo())
  expect(editor.drag({ space: 'pixel', x: 102, y: 102 })).toMatchObject({ refused: 'deleted' })
})

test('A01 wraps notes at measured word boundaries and restores background on undo [cap:BO-13]', () => {
  expect(board.listed('styleFrame')?.role).toBe('editor')
  const session = setup()
  const note = { ...style, preset: 'note', size: 16 } satisfies BoardEdit
  value(session.edit([note, { edit: 'renameFrame', id: 'b_1', label: 'The project needs a longer label' }]))
  const initial = value(vector(session.reader, region, fonts)).bytes
  expect([...everyElement(readXml(textOfBytes(initial)))].filter(node => node.name === 'text').length).toBeGreaterThan(1)
  value(session.edit([{ ...note, fill: '#aaeeff' }]))
  expect(textOfBytes(value(vector(session.reader, region, fonts)).bytes)).toContain('#aaeeff')
  value(session.undo())
  expect(value(vector(session.reader, region, fonts)).bytes).toEqual(initial)
  value(session.redo())
  expect(textOfBytes(value(vector(session.reader, region, fonts)).bytes)).toContain('#aaeeff')
})
