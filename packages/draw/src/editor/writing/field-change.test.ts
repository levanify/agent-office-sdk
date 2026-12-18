import { describe, expect, it } from 'vitest'
import { fieldChange } from './field-change.ts'
import { followed, remember, shifted } from './following.ts'
import type { WrittenText } from './written-text.ts'

const at = (text: string, from: number, to = from) => ({ text, from, to })
describe('what changed in the hidden field', () => {
  it('W08 says where a letter went, also between equal letters', () => {
    expect(fieldChange(at('aaaa', 2), at('aaaaa', 3))).toEqual({ from: 2, to: 2, text: 'a' })
    expect(fieldChange(at('12', 2), at('1', 1))).toEqual({ from: 1, to: 2, text: '' })
  })
  it('W08 replaces what was chosen, and a letter that the Mac swaps for one with an accent', () => {
    expect(fieldChange(at('The margin', 4, 10), at('The x', 5))).toEqual({ from: 4, to: 10, text: 'x' })
    expect(fieldChange(at('cafe', 4), at('café', 4))).toEqual({ from: 3, to: 4, text: 'é' })
    expect(fieldChange(at('aab', 1, 2), at('aab', 2))).toEqual({ from: 1, to: 2, text: 'a' })
    expect(fieldChange(at('same', 2), at('same', 2))).toBeUndefined()
  })
})
describe('a caret while others write', () => {
  const textOf = (blocks: ReadonlyMap<string, string>): WrittenText => {
    const ids = [...blocks.keys()]
    return { textOf: (b) => blocks.get(b), beside: (b, by) => ids[(ids.includes(b) ? ids.indexOf(b) : -5) + by], ends: (b) => ({ first: ids[0] ?? b, last: ids.at(-1) ?? b }), order: (a, b) => ids.indexOf(a) - ids.indexOf(b), rightToLeft: () => false, caretOf: () => undefined, spotAt: () => undefined, framesOf: () => [], lineOf: () => ({ from: 0, to: 0 }), upright: () => undefined }
  }
  it('E01 stays at its letter when somebody writes before it, and when its words are replaced', () => {
    expect([shifted('The margin', 'Then, the margin', 8), shifted('abc', 'abcd', 3), shifted('one two three', 'one 2 three', 6)]).toEqual([14, 3, 5])
  })
  it('E01 goes to the end of the paragraph before when somebody deletes its own', () => {
    const before = textOf(new Map([['a', 'First'], ['b', 'Second'], ['c', 'Third']])), known = remember(before, { block: 'b', at: 3 })
    expect(followed(textOf(new Map([['a', 'First one'], ['c', 'Third']])), known)).toEqual({ block: 'a', at: 9 })
    expect(followed(textOf(new Map([['c', 'Third']])), known)).toEqual({ block: 'c', at: 0 })
    expect(followed(textOf(new Map([['z', 'New']])), known)).toEqual({ block: 'z', at: 0 })
  })
})
