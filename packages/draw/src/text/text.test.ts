import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { loadFonts, type FontBook } from '../fonts/font-book.ts'
import { caretAt, placeAt, selectionFrames } from './caret.ts'
import { drawText, layoutText, scaleToFit, type TextBox, type TextLayout } from './lay-text.ts'
import { plainParagraph, type Paragraph, type TextRun } from './paragraph.ts'

let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts((file) => readFile(new URL(`../../fonts/${file}`, import.meta.url))) })
const arial = { family: 'Arial', bold: false, italic: false }
const run = (text: string, more: Partial<TextRun> = {}): TextRun => ({ text, font: arial, size: 10, colour: '#000000', ...more })
const box = (width: number, more: Partial<TextBox> = {}): TextBox => ({ frame: { x: 0, y: 0, width, height: 100 }, wrap: true, anchor: 'top', ...more })
const textOf = (layout: TextLayout): readonly string[] => layout.lines.map(({ laid, line }) => laid.shaped.text.slice(line.from, line.to))
const lay = (paragraphs: readonly Paragraph[], width: number, more: Partial<TextBox> = {}): TextLayout => layoutText(paragraphs, box(width, more), fonts)

describe('breaking lines', () => {
  it('D01 breaks between words, keeps a space with the word before it, and cuts a word that is too long', () => {
    expect(textOf(lay([plainParagraph([run('Revenue grew by twelve percent')])], 70))).toEqual(['Revenue grew ', 'by twelve ', 'percent'])
    expect(textOf(lay([plainParagraph([run('a Donaudampfschifffahrt')])], 50))).toEqual(['a ', 'Donaudam', 'pfschifffahr', 't'])
  })
  it('D01 breaks Japanese between characters, but never before a full stop', () => {
    expect(textOf(lay([plainParagraph([run('日本語の文章。次', { size: 10 })])], 40)).every((line) => !line.startsWith('。'))).toBe(true)
  })
  it('D01 measures a line that has several fonts by the tallest of them', () => {
    const one = lay([plainParagraph([run('small')])], 200), two = lay([plainParagraph([run('small '), run('BIG', { size: 30 })])], 200)
    expect(two.lines[0]?.line.height).toBeCloseTo((one.lines[0]?.line.height ?? 0) * 3, 5)
  })
  it('D01 moves text to a tab stop, also one that text ends at', () => {
    const tabs = [{ at: 100, align: 'right', leader: '.' }, { at: 150, align: 'left' }] as const, layout = lay([plainParagraph([run('Sales\t12.5\tnext')], { tabs })], 300)
    expect(caretAt(layout, { paragraph: 0, at: 10 })?.x).toBeCloseTo(100, 5)
    expect(caretAt(layout, { paragraph: 0, at: 11 })?.x).toBeCloseTo(150, 5)
    expect(drawText(layout).some((i) => i.kind === 'glyphs' && /^\.+$/.test(i.text))).toBe(true)
  })
  it('D01 hangs a bullet before the text of every line', () => {
    const bullet = { text: '•', font: arial, size: 10, colour: '#FF0000' }, layout = lay([plainParagraph([run('one two three four five six')], { left: 18, first: -18, bullet })], 80)
    expect(layout.lines.length).toBeGreaterThan(1)
    expect(layout.lines.map((l) => l.line.x)).toEqual(layout.lines.map(() => 18))
    expect(drawText(layout)[0]).toMatchObject({ kind: 'glyphs', text: '•', colour: '#FF0000', glyphs: [{ x: 0 }] })
  })
  it('D01 fills every line of a justified paragraph but the last', () => {
    const layout = lay([plainParagraph([run('one two three four five six seven')], { align: 'justify' })], 80), ends = layout.lines.map((l) => caretAt(layout, { paragraph: 0, at: l.line.shownTo }, true)?.x ?? 0)
    expect(ends.slice(0, -1).every((x) => Math.abs(x - 80) < 0.01)).toBe(true)
    expect(ends.at(-1)).toBeLessThan(79)
  })
})
describe('placing text in a box', () => {
  it('D02 gives text that fits its full size, and shrinks text that has one line too many', () => {
    const words = (n: number): readonly Paragraph[] => [plainParagraph([run('word '.repeat(n).trim(), { size: 20 })])]
    expect(scaleToFit(words(12), box(200), fonts)).toEqual({ font: 1, spacing: 0 })
    const scale = scaleToFit(words(30), box(200), fonts)
    expect(scale.font).toBeLessThan(1)
    expect(layoutText(words(30), box(200, { scale }), fonts).overflow).toBe(0)
  })
  it('D07 finds the character under the pointer, and the place of every character', () => {
    const layout = lay([plainParagraph([run('Revenue grew '), run('by twelve', { font: { ...arial, bold: true } }), run(' percent')]), plainParagraph([run('Second')])], 90)
    for (const [paragraph, length] of [[0, 30], [1, 6]] as const) {
      for (let at = 0; at < length; at++) {
        const caret = caretAt(layout, { paragraph, at })
        expect(placeAt(layout, (caret?.x ?? 0) + 0.1, (caret?.top ?? 0) + 2)).toEqual({ paragraph, at })
      }
    }
    expect(selectionFrames(layout, { paragraph: 0, at: 3 }, { paragraph: 1, at: 2 }).length).toBeGreaterThan(2)
  })
  it('D07 reads Hebrew from the right, with its numbers from the left', () => {
    const layout = lay([plainParagraph([run('שלום 123 עולם')], { rightToLeft: true })], 200), x = (at: number): number => caretAt(layout, { paragraph: 0, at })?.x ?? 0
    expect(x(0)).toBeCloseTo(200, 4)
    expect(x(1)).toBeLessThan(x(0))
    expect(x(6)).toBeGreaterThan(x(5))
    expect(x(10)).toBeLessThan(x(5))
  })
  it('D07 keeps Arabic words in their order, also when the space between them comes from another font', () => {
    const layout = lay([plainParagraph([run('مرحبا بالعالم')], { rightToLeft: true })], 200), x = (at: number): number => caretAt(layout, { paragraph: 0, at })?.x ?? 0
    expect([x(0) > x(5), x(5) > x(6), x(6) > x(12)]).toEqual([true, true, true])
  })
  it('D07 puts text in the middle, in columns and on its side', () => {
    const one = lay([plainParagraph([run('Title')], { align: 'center' })], 200, { anchor: 'middle' }), height = one.height
    expect(one.lines[0]?.top).toBeCloseTo((100 - height) / 2, 5)
    expect(lay([plainParagraph([run('word '.repeat(60))])], 200, { columns: { count: 2, gap: 20 } }).lines.at(-1)?.left).toBe(110)
    expect(drawText(lay([plainParagraph([run('Side')])], 20, { turn: 270 }))[0]).toMatchObject({ kind: 'group', matrix: [0, -1, 1, 0, 0, 100] })
  })
  it('D05 says which font it replaced, and which characters nobody can draw', () => {
    const font = (family: string): TextRun => run('Plan', { font: { ...arial, family } })
    expect(lay([plainParagraph([font('Arial')])], 200).notExact).toEqual([])
    expect(lay([plainParagraph([font('Univers')])], 200).notExact.join()).toContain('Univers is drawn with Liberation Sans')
    expect(lay([plainParagraph([run('売上')])], 200).notExact.join()).toContain('売 上')
    expect(lay([plainParagraph([run('a → b ✓')])], 200).notExact).toEqual([])
  })
})
