import { Result } from 'effect'
import { readAs, isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf, pdf } from '../public.ts'
import { plan } from './positioned-text.cases.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
function operation(name: string) {
  const command = pdf.edits.find((item) => item.name === name)
  expect(command).toBeDefined()
  if (command === undefined) throw Error('Missing registered operation')
  return command
}
const input = { revision: 0, page: 2, text: 'Alpha\nBeta', size: 10, box: { x: 12, y: 10, width: 30, height: 22 } }
const style = {
  revision: 0,
  id: 'p_4g0R',
  start: 1,
  end: 4,
  font: 'Courier',
  weight: 'bold',
  color: '#ff0000',
} as const
const moved = { revision: 0, id: 'p_4g0R', box: { x: 20, y: 5, width: 18, height: 46 }, fit: 'wrap' } as const
it('L09 discovers PDF text creation and replacement and retains both baselines after reopening [cap:PD-08] [cap:CMD-PDF-SET-TEXT-BOX]', () => {
  const command = operation('setTextBox')
  expect(Result.isSuccess(readAs(command.input, input))).toBe(true)
  expect(Result.isSuccess(readAs(command.input, { ...input, text: '日本語' }))).toBe(false)
  const draft = done(done(openPdf(plan())).edit('editor', shelfContext()))
  expect(draft.setTextBox(input)).toBe(1)
  expect(draft.setTextBox(input)).toBe(1)
  const fresh = done(done(openPdf(done(draft.save()))).edit('editor', shelfContext()))
  const replace = { revision: 0, id: 'p_4g0R', text: 'Gamma\nBeta' }
  expect(Result.isSuccess(readAs(command.input, replace))).toBe(true)
  expect(fresh.setTextBox(replace)).toBe(1)
  const saved = done(fresh.save())
  expect(done(openPdf(saved)).textBoxes()[0]).toMatchObject({
    id: replace.id,
    text: replace.text,
    lines: [
      { start: 0, baseline: 18, width: 30 },
      { start: 6, baseline: 30, width: 24 },
    ],
  })
  expect(fresh.undo()).toBe(2)
  expect(fresh.textBoxes()[0]?.text).toBe(input.text)
  expect(fresh.redo()).toBe(3)
  expect(fresh.save()).toEqual(saved)
})
it('L09 discovers a PDF range style and preserves the untouched text during refusal and retry [cap:PD-09] [cap:CMD-PDF-SET-TEXT-STYLE]', () => {
  const command = operation('setTextStyle')
  expect(Result.isSuccess(readAs(command.input, style))).toBe(true)
  const original = plan('written')
  const draft = done(done(openPdf(original)).edit('editor', shelfContext()))
  expect(draft.setTextStyle({ ...style, font: 'Unknown' })).toHaveProperty('refused', 'unsupported')
  expect(draft.setTextStyle({ ...style, end: 7 })).toHaveProperty('refused', 'invalid')
  expect(draft.save()).toEqual(original)
  expect(draft.setTextStyle(style)).toBe(1)
  expect(draft.setTextStyle(style)).toBe(1)
  const saved = done(draft.save())
  expect(done(openPdf(saved)).textBoxes()[0]).toMatchObject({
    text: input.text,
    styles: [{ start: 1, end: 4, color: '#ff0000', weight: 'bold' }],
  })
  expect(draft.undo()).toBe(2)
  expect(draft.save()).toEqual(original)
  expect(draft.redo()).toBe(3)
  expect(draft.save()).toEqual(saved)
})
it('L09 discovers PDF text positioning and keeps soft wraps distinct from explicit breaks after reopen [cap:PD-10] [cap:CMD-PDF-SET-TEXT-BOUNDS]', () => {
  const command = operation('setTextBounds')
  expect(Result.isSuccess(readAs(command.input, moved))).toBe(true)
  const original = plan('written')
  const draft = done(done(openPdf(original)).edit('editor', shelfContext()))
  expect(draft.setTextBounds({ ...moved, fit: 'strict' })).toHaveProperty('refused', 'invalid')
  expect(draft.save()).toEqual(original)
  expect(draft.setTextBounds(moved)).toBe(1)
  expect(draft.setTextBounds(moved)).toBe(1)
  const saved = done(draft.save())
  const next = done(openPdf(saved)).textBoxes()[0]
  expect(next).toMatchObject({ id: moved.id, text: input.text, box: moved.box, fit: 'wrap' })
  expect(next?.lines.map((item) => [item.start, item.baseline])).toEqual([
    [0, 13],
    [3, 25],
    [6, 37],
    [9, 49],
  ])
  expect(draft.undo()).toBe(2)
  expect(draft.save()).toEqual(original)
  expect(draft.redo()).toBe(3)
  expect(draft.save()).toEqual(saved)
})
