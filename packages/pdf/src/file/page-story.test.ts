import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { cropped } from './text-bounds.cases.ts'

const fonts = await loadFonts(
  (name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)),
  ['Liberation Mono'],
)
const face = fonts.face({ family: 'Liberation Mono', bold: false, italic: false })
function good<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
it('L09 rotates wrapped PDF text about its crop and keeps search, drawing and edits aligned [cap:PD-22] [cap:CMD-PDF-ROTATE-PAGES]', () => {
  const original = cropped('wrapped')
  const reader = good(openPdf(original, face))
  const draft = good(reader.edit('editor', shelfContext()))
  expect(draft.rotatePages({ revision: 0, ids: ['3 0 R'], angle: 90 })).toBe(1)
  const saved = good(draft.save())
  const rotated = good(openPdf(saved, face))
  expect(rotated.textBoxes()).toEqual(reader.textBoxes())
  expect(good(rotated.search({ query: 'ha' }))[0]?.quads[0]).toEqual([63, 12, 63, 18, 53, 18, 53, 12])
  const drawing = good(rotated.render({ page: 1 })).drawing
  expect(drawing).toMatchObject({
    width: 85,
    height: 135,
    instructions: [{ inside: [{ matrix: [0, 1, -1, 0, 85, 0] }] }],
  })
  const region = good(rotated.render({ page: 1, scale: 2, region: { x: 7, y: 3, width: 74, height: 110 } })).drawing
  expect(region).toMatchObject({
    width: 148,
    height: 220,
    instructions: [{ inside: [{ matrix: [0, 2, -2, 0, 156, -6] }] }],
  })
  const preview = good(rotated.thumbnail({ page: 1, size: 270 }))
  expect(preview.drawing.width / preview.drawing.height).toBeCloseTo(85 / 135)
  const next = good(rotated.edit('editor', shelfContext()))
  expect(next.setTextBox({ id: 'p_3g0R', revision: 0, text: 'Delta\nBeta' })).toBe(1)
  const copy = good(openPdf(good(next.save()), face))
  expect(copy.textBoxes()[0]).toMatchObject({ text: 'Delta\nBeta', box: { x: 12, y: 10, width: 18, height: 46 } })
  expect(good(copy.search({ query: 'ta' }))[0]?.quads[0]).toEqual([63, 12, 63, 18, 53, 18, 53, 12])
  expect(next.undo()).toBe(2)
  expect(next.save()).toEqual(saved)
  expect(draft.undo()).toBe(2)
  expect(draft.save()).toEqual(original)
  expect(draft.redo()).toBe(3)
  expect(draft.save()).toEqual(saved)
  expect(openPdf(cropped('mismatch'))).toHaveProperty('refused')
})
