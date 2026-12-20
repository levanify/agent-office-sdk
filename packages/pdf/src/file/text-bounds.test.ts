import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { cropped } from './text-bounds.cases.ts'

const text = 'Alpha\nBeta', id = 'p_3g0R'
const wide = { x: 105, y: 63, width: 30, height: 22 }
const narrow = { x: 12, y: 10, width: 18, height: 46 }
const wrap = { revision: 1, id, box: narrow, fit: 'wrap' } as const
const insert = { revision: 0, page: 1, box: wide, text, size: 10 }
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

it('L09 restores soft line starts and baseline positions relative to an offset PDF crop [cap:PD-10]', () => {
  const opened = openPdf(cropped('wrapped'))
  expect(opened).toMatchObject({ count: 1 })
  const reader = done(opened)
  expect(reader.textBoxes()[0]).toMatchObject({ text, box: narrow, fit: 'wrap', lines: [
    { start: 0, baseline: 18, width: 18 }, { start: 3, baseline: 30, width: 12 },
    { start: 6, baseline: 42, width: 18 }, { start: 9, baseline: 54, width: 6 },
  ] })
  expect(done(reader.search({ query: 'ha' }))[0]?.quads[0]).toEqual([12, 22, 18, 22, 18, 32, 12, 32])
  expect(openPdf(cropped('mismatch'))).toHaveProperty('refused')
})
it('L09 moves and wraps a styled PDF word then widens it after reopening without removing a hard break [cap:PD-10]', () => {
  const pdf = done(openPdf(cropped())), first = done(pdf.edit('editor', shelfContext())), other = done(pdf.edit('editor', shelfContext()))
  const style = { start: 1, end: 5, color: '#aa0044', weight: 'bold', font: 'Courier' } as const
  expect(first.setTextBox(insert)).toBe(1)
  expect(first.setTextStyle({ revision: 1, id, ...style })).toBe(2)
  const before = done(first.save()), move = { ...wrap, revision: 2 }
  expect(first.setTextBounds(move)).toBe(3)
  expect(first.setTextBounds(move)).toBe(3)
  expect(first.setTextBounds({ ...move, box: wide })).toHaveProperty('refused', 'changed_since')
  const saved = done(first.save()), reopened = done(openPdf(saved))
  expect(reopened.textBoxes()[0]).toMatchObject({ text, box: narrow, styles: [style] })
  expect(first.undo()).toBe(4)
  expect(first.save()).toEqual(before)
  expect(first.redo()).toBe(5)
  expect(first.save()).toEqual(saved)
  expect(other.save()).toEqual(cropped())
  const second = done(reopened.edit('editor', shelfContext()))
  expect(second.setTextBounds({ id, revision: 0, box: wide, fit: 'strict' })).toBe(1)
  const expanded = done(openPdf(done(second.save())))
  expect(expanded.textBoxes()).toEqual(done(openPdf(before)).textBoxes())
  expect(done(expanded.search({ query: 'Beta' }))[0]?.quads[0]).toEqual([105, 75, 111, 75, 111, 85, 105, 85])
  expect(second.undo()).toBe(2)
  expect(second.save()).toEqual(saved)
})
it('L09 reports clipping and preserves redo for an invalid resize or a one-point crop overrun [cap:PD-10]', () => {
  const editor = done(done(openPdf(cropped())).edit('editor', shelfContext()))
  expect(editor.setTextBox(insert)).toBe(1)
  const before = done(editor.save())
  expect(editor.setTextBounds(wrap)).toBe(2)
  expect(editor.undo()).toBe(3)
  for (const box of [{ ...wide, x: 106 }, { ...wide, y: 64 }, { ...narrow, height: 45 }, { ...narrow, width: 5 }]) {
    const result = editor.setTextBounds({ ...wrap, revision: 3, box })
    expect(result).toHaveProperty('refused', 'invalid')
    if (!isRefusal(result)) throw new Error('Expected a clipping refusal')
    expect(result.message).toMatch(/clip/i)
  }
  expect(editor.setTextBounds({ ...wrap, revision: 3, fit: 'strict' })).toHaveProperty('refused', 'invalid')
  expect(editor.setTextBounds({ ...wrap, revision: 3, id: 'p_7g0R' })).toHaveProperty('refused', 'deleted')
  expect(editor.save()).toEqual(before)
  expect(editor.redo()).toBe(4)
})
it('L09 keeps spaces and empty lines intact when a PDF style is applied after wrapping [cap:PD-10]', () => {
  const editor = done(done(openPdf(cropped())).edit('editor', shelfContext()))
  const spaced = 'A  B\n\n C'
  expect(editor.setTextBox({ ...insert, text: spaced, box: { x: 1, y: 1, width: 80, height: 50 } })).toBe(1)
  expect(editor.setTextBounds({ ...wrap, box: { ...narrow, width: 12 } })).toBe(2)
  expect(editor.setTextStyle({ revision: 2, id, start: 0, end: 4, font: 'Courier', weight: 'bold', color: '#2200aa' })).toBe(3)
  const box = done(openPdf(done(editor.save()))).textBoxes()[0]
  expect(box?.text).toBe(spaced)
  expect(box?.lines.map((line) => line.start)).toEqual([0, 2, 5, 6])
  expect(box?.styles).toHaveLength(1)
})
