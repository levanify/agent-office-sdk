import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { loadFonts, type FontBook } from '../../fonts/font-book.ts'
import { layoutText } from '../../text/lay-text.ts'
import { plainParagraph } from '../../text/paragraph.ts'
import { writing, type Spot, type Writing } from '../states/writing.ts'
import { goFrom, type Going } from './going.ts'
import { meaningOf, type KeyPress } from './keys.ts'
import { writtenIn } from './laid-text.ts'
import { textBetween, type WrittenText } from './written-text.ts'

let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts((file) => readFile(new URL(`../../../fonts/${file}`, import.meta.url))) })
function written(texts: readonly string[], width: number, rightToLeft = false): WrittenText {
  const run = (text: string) => ({ text, font: { family: 'Arial', bold: false, italic: false }, size: 10, colour: '#000000' })
  const layout = layoutText(texts.map((t) => plainParagraph([run(t)], { rightToLeft })), { frame: { x: 0, y: 0, width, height: 400 }, wrap: true, anchor: 'top' }, fonts)
  return writtenIn({ page: 0, layout, paragraphs: texts.map((text, i) => ({ block: String(i), text })), height: 30 })
}
const go = (text: WrittenText, from: Spot, ...ways: readonly Going[]): Writing => ways.reduce((s, way) => { const { to, column } = goFrom(text, s, way, false, 'end'); return writing.step(s, { kind: 'choose', anchor: to, head: to, column }) }, writing.start(from))

describe('where a key leads', () => {
  const texts = ['Revenue grew by twelve percent', 'up', 'Costs fell in the second half']
  it('W08 goes up and down at one column, also over a short line', () => {
    const text = written(texts, 400), x = text.caretOf({ block: '0', at: 12 })?.x ?? 0, down = go(text, { block: '0', at: 12 }, 'down'), twice = go(text, { block: '0', at: 12 }, 'down', 'down')
    expect(down.head).toEqual({ block: '1', at: 2 })
    expect(twice.head.block).toBe('2')
    expect(Math.abs((text.caretOf(twice.head)?.x ?? 0) - x)).toBeLessThan(4)
    expect(go(text, { block: '0', at: 12 }, 'down', 'down', 'up', 'up').head).toEqual({ block: '0', at: 12 })
  })
  it('W08 stands at the end of a line that breaks, and not at the start of the next one', () => {
    const text = written(['Revenue grew by twelve percent'], 70), end = go(text, { block: '0', at: 3 }, 'lineEnd')
    expect(end.head).toEqual({ block: '0', at: 13, endOfLine: true })
    expect(text.caretOf(end.head)?.y).toBe(0)
    expect(text.caretOf({ block: '0', at: 13 })?.y).toBeGreaterThan(0)
    expect(go(text, end.head, 'lineStart').head).toEqual({ block: '0', at: 0 })
    expect(go(text, end.head, 'right').head).toEqual({ block: '0', at: 14 })
  })
  it('W08 goes on into the next paragraph, and stops at the ends of the text', () => {
    const text = written(texts, 400)
    expect(go(text, { block: '0', at: 30 }, 'right').head).toEqual({ block: '1', at: 0 })
    expect(go(text, { block: '1', at: 0 }, 'left').head).toEqual({ block: '0', at: 30 })
    expect(go(text, { block: '0', at: 5 }, 'up').head).toEqual({ block: '0', at: 0 })
    expect(go(text, { block: '2', at: 5 }, 'down').head).toEqual({ block: '2', at: 29 })
    expect(go(text, { block: '1', at: 1 }, 'end').head).toEqual({ block: '2', at: 29 })
  })
  it('W08 goes the other way in text from right to left', () => {
    expect(go(written(['\u05d0\u05d1\u05d2'], 400, true), { block: '0', at: 1 }, 'left').head.at).toBe(2)
  })
  it('W08 copies what is chosen over several paragraphs', () => {
    expect(textBetween(written(texts, 400), { block: '0', at: 23 }, { block: '2', at: 5 })).toBe('percent\nup\nCosts')
  })
})
describe('keys', () => {
  const press = (key: string, more: Partial<KeyPress> = {}): KeyPress => ({ key, shiftKey: false, ctrlKey: false, metaKey: false, altKey: false, ...more })
  it('W08 knows the keys of a Mac and those of Windows', () => {
    expect(meaningOf(press('ArrowRight', { altKey: true }), true)).toEqual({ kind: 'go', to: 'wordRight', more: false })
    expect(meaningOf(press('ArrowRight', { metaKey: true, shiftKey: true }), true)).toEqual({ kind: 'go', to: 'lineEnd', more: true })
    expect(meaningOf(press('a', { ctrlKey: true }), true)).toEqual({ kind: 'go', to: 'paragraphStart', more: false })
    expect(meaningOf(press('a', { ctrlKey: true }), false)).toEqual({ kind: 'all' })
    expect(meaningOf(press('ArrowRight', { ctrlKey: true }), false)).toEqual({ kind: 'go', to: 'wordRight', more: false })
    expect(meaningOf(press('Home', { ctrlKey: true }), false)).toEqual({ kind: 'go', to: 'start', more: false })
    expect(meaningOf(press('Backspace', { metaKey: true }), true)).toEqual({ kind: 'erase', what: 'lineBefore' })
    expect(meaningOf(press('Backspace', { ctrlKey: true }), false)).toEqual({ kind: 'erase', what: 'wordBefore' })
    expect(meaningOf(press('b', { metaKey: true }), true)).toBeUndefined()
    expect(meaningOf(press('x'), true)).toBeUndefined()
  })
})
