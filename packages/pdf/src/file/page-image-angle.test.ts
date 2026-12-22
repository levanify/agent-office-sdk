import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { scanBytes } from './insert-image.cases.ts'
import { plan } from './positioned-text.cases.ts'

function good<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
it('L09 adds the first angle to a managed PDF image page without changing its placement [cap:PD-22] [cap:CMD-PDF-ROTATE-PAGES]', () => {
  const blank = good(openPdf(plan()))
  const draft = good(blank.edit('editor', { ...shelfContext(), upload: scanBytes }))
  const box = { x: 40, y: 30, width: 60, height: 20 }
  expect(draft.insertImage({ page: 1, box, asset: 'scan', id: 'i_A', revision: 0 })).toBe(1)
  const original = good(draft.save())
  expect(Buffer.from(original).toString('latin1')).not.toContain('/Rotate')
  const reader = good(openPdf(original))
  const editor = good(reader.edit('editor', shelfContext()))
  expect(editor.rotatePages({ ids: ['3 0 R'], angle: 90, revision: 0 })).toBe(1)
  const bytes = good(editor.save())
  expect(Buffer.from(bytes).includes(scanBytes())).toBe(true)
  const rotated = good(openPdf(bytes))
  expect(rotated.images()).toEqual(reader.images())
  const rendered = good(rotated.render({ page: 1 }))
  expect(rendered.images).toEqual([{ id: 'i_A', angle: 0, matrix: [0, 60, -20, 0, 70, 40] }])
  expect(rendered.imageAt(60, 70)).toBe('i_A')
  expect(rendered.imageAt(80, 40)).toBeUndefined()
  expect(editor.undo()).toBe(2)
  expect(editor.save()).toEqual(original)
  expect(editor.redo()).toBe(3)
  expect(editor.save()).toEqual(bytes)
})
