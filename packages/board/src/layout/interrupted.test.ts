import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { fromBase64, loadFonts, pictureSize, type FontBook } from '@office/draw'
import { bytesOfText } from '@office/ooxml'
import { beforeAll, expect, test } from 'vitest'
import { boards } from '../public.ts'

let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts(file => readFile(new URL('../../../draw/fonts/' + file, import.meta.url))) })
function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const bounds = { x: 0, y: 0, width: 518, height: 345 }
function sample() {
  const session = boards.create('Page', { context: () => ({ ids: { next: () => '1' }, author: 'u_1', now: '2026-01-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) })
  value(session.edit([{ edit: 'addFrame', ...bounds, label: 'Visible', clip: true }]))
  return session.reader
}

test('F03 refuses an interrupted PNG with matching dimensions but only the IHDR chunk [cap:BO-45]', () => {
  const job = value(boards.raster(sample(), { format: 'png', bounds, scale: 1 }, fonts))
  const bytes = fromBase64('iVBORw0KGgoAAAANSUhEUgAAAgYAAAFZCAYAAADjD+cf')
  expect(pictureSize(bytes)).toMatchObject({ across: 518, down: 345 })
  expect(job.finish(bytes)).toMatchObject({ refused: 'invalid' })
})

test('F03 refuses a JPEG interrupted after its matching frame header [cap:BO-46]', () => {
  const job = value(boards.raster(sample(), { format: 'jpeg', quality: 86, background: '#ffffff', bounds, scale: 1 }, fonts))
  const bytes = new Uint8Array([255, 216, 255, 192, 0, 17, 8, 1, 89, 2, 6, 3, 1, 34, 0, 2, 17, 1, 3, 17, 1])
  expect(pictureSize(bytes)).toMatchObject({ across: 518, down: 345 })
  expect(job.finish(bytes)).toMatchObject({ refused: 'invalid' })
})

test('F03 refuses a PDF missing the cross reference despite the expected page count [cap:BO-48]', () => {
  const job = value(boards.pdf(sample(), ['b_1'], 1, fonts))
  const bytes = bytesOfText('%PDF-1.7\n1 0 obj\n<< /Type /Page >>\nendobj\n%%EOF\n')
  expect(job.finish({ count: 1, bytes })).toMatchObject({ refused: 'invalid' })
})
