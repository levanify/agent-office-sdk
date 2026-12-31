import { Result } from 'effect'
import { readAs, isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf, pdf } from '../public.ts'
import { layered } from './layer-visibility.cases.ts'
function accept<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw Error(item.message)
  return item
}
it('L09 discovers the typed PDF layer command, edits the hidden layer and reopens independently ordered groups [cap:PD-07] [cap:CMD-PDF-SET-LAYER]', () => {
  const original = layered()
  const reader = accept(openPdf(original))
  const writer = accept(reader.edit('editor', shelfContext()))
  const command = pdf.edits.find((item) => String(item.name) === 'setLayer')
  expect(command).toBeDefined()
  const [green, red] = reader.layers()
  if (!green || !red || !command) throw Error('Expected both layer groups')
  const edit = { revision: 0, id: green.id, view: true, print: false, order: 2 }
  expect(Result.isSuccess(readAs(command.input, edit))).toBe(true)
  expect(Result.isSuccess(readAs(command.input, { ...edit, order: 0 }))).toBe(false)
  expect(writer.setLayer(edit)).toBe(1)
  expect(writer.setLayer(edit)).toBe(1)
  expect(writer.setLayer({ revision: 1, id: red.id, view: false, print: true })).toBe(2)
  const saved = accept(writer.save())
  expect(accept(openPdf(saved)).layers()).toEqual([
    { ...red, view: false, print: true, order: 1 },
    { ...green, view: true, print: false, order: 2 },
  ])
  expect(writer.undo()).toBe(3)
  expect(writer.undo()).toBe(4)
  expect(writer.save()).toEqual(original)
  expect(writer.redo()).toBe(5)
  expect(writer.redo()).toBe(6)
  expect(writer.save()).toEqual(saved)
})
