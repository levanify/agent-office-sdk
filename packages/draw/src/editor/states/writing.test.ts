import { describe, expect, it } from 'vitest'
import { savedOffset, withDraft, writing, type Typed, type Writing } from './writing.ts'

const saved = 'The margin fell'
const begin = (at: number): Writing => writing.start({ block: 'a', at })
const type = (s: Writing, text: string, over: Partial<Typed> = {}): Writing => {
  const shown = s.draft === undefined ? saved : withDraft(saved, s.draft), { at } = s.head
  return writing.step(s, { kind: 'type', typed: { block: 'a', from: at, to: at, shown, text, caret: at + text.length, composing: undefined, ...over } })
}
const shownIn = (s: Writing): string => (s.draft === undefined ? saved : withDraft(saved, s.draft))

describe('typing into a paragraph', () => {
  it('W08 gathers letters, and letters taken away again, into one change', () => {
    let s = type(type(begin(4), 'x'), 'y')
    s = type(s, '', { from: 5, to: 6, caret: 5 })
    expect(s.draft).toEqual({ block: 'a', from: 4, to: 4, text: 'x', composing: undefined })
    expect(shownIn(s)).toBe('The xmargin fell')
    s = type(s, '', { from: 2, to: 5, caret: 2 })
    expect(shownIn(s)).toBe('Thmargin fell')
    expect(s.draft).toMatchObject({ from: 2, to: 4, text: '' })
    s = type(s, '', { from: 2, to: 5, caret: 2 })
    expect(shownIn(s)).toBe('Thgin fell')
  })
  it('W08 knows where each letter that is seen stands in the file', () => {
    const { draft } = type(begin(4), 'gross ')
    expect([0, 4, 7, 10, 12].map((at) => savedOffset(draft, 'a', at))).toEqual([0, 4, 4, 4, 6])
    expect(savedOffset(draft, 'b', 12)).toBe(12)
  })
  it('W08 keeps what is being composed apart until it is final', () => {
    let s = type(begin(4), 'に', { composing: { from: 4, to: 5 } })
    s = type(s, '日本', { from: 4, to: 5, caret: 6, composing: { from: 4, to: 6 } })
    expect(s.draft).toEqual({ block: 'a', from: 4, to: 4, text: '日本', composing: { from: 4, to: 6 } })
    s = type(s, '', { composing: undefined })
    expect(s.draft?.composing).toBeUndefined()
    expect(shownIn(s)).toBe('The 日本margin fell')
  })
  it('R02 does not move the caret away from letters that are not written down yet', () => {
    const s = type(begin(4), 'x')
    expect(writing.step(s, { kind: 'choose', anchor: { block: 'b', at: 0 }, head: { block: 'b', at: 0 } })).toBe(s)
    expect(writing.step(writing.step(s, { kind: 'written' }), { kind: 'choose', anchor: { block: 'b', at: 0 }, head: { block: 'b', at: 0 } }).head).toEqual({ block: 'b', at: 0 })
  })
  it('R02 moves typed letters along when somebody writes before them, and loses none', () => {
    const s = writing.step(type(begin(4), 'x'), { kind: 'rebased', from: 9, to: 9 })
    expect(s.draft).toMatchObject({ from: 9, to: 9, text: 'x' })
    expect(s.head).toEqual({ block: 'a', at: 10 })
  })
})
describe('choosing with the mouse', () => {
  const at = (n: number) => ({ block: 'a', at: n }), word = { from: at(4), to: at(10) }
  it('W08 keeps the first word chosen, whichever way the mouse goes', () => {
    const s = writing.step(begin(0), { kind: 'pull', by: 'word', held: word })
    const back = writing.step(s, { kind: 'pullTo', over: { from: at(0), to: at(3) }, order: -1 }), on = writing.step(back, { kind: 'pullTo', over: { from: at(11), to: at(15) }, order: 1 })
    expect([back.anchor.at, back.head.at, on.anchor.at, on.head.at]).toEqual([10, 0, 4, 15])
    expect(writing.step(on, { kind: 'letGo' })).toMatchObject({ pulling: undefined, head: at(15) })
  })
})
