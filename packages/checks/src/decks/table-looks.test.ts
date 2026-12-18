import { readFile } from 'node:fs/promises'
import { isRefusal } from '@office/core'
import { deckPages, emptyDeck, readDeck, saveSnapshot, type DeckReader } from '@office/deck'
import { loadFonts, type FontBook, type Instruction } from '@office/draw'
import { beforeAll, describe, expect, it } from 'vitest'
import { asFile, changedFile, TryDeck } from './try-deck.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url), slide = 'Slide 1', table = 'Slide 1/Table 1', red = { colour: '#FF0000', width: 2 }, blue = { colour: '#0000FF', width: 1 }
const years = ['2025A', '2026E', '2027E'], rows = ['Revenue', 'Growth', 'Gross profit', 'EBITDA', 'EBIT', 'Tax', 'Capital spending', 'Working capital', 'Free cash flow'], content = [['SEK million', ...years], ...rows.map((name, i) => [name, ...years.map((_, k) => `${300 + i * 10 + k}.4`)])]
const flat = (all: readonly Instruction[]): readonly Instruction[] => all.flatMap((i) => ('inside' in i ? [i, ...flat(i.inside)] : [i]))
const blank = (): TryDeck => { const file = new TryDeck(saveSnapshot(emptyDeck('Model'))); file.does({ edit: 'addSlide', layout: 'Blank' }); return file }
describe('how tables look', () => {
  let fonts: FontBook
  beforeAll(async () => { fonts = await loadFonts((file) => readFile(new URL(file, fontFolder))) })
  const drawn = (deck: DeckReader): readonly Instruction[] => flat(deckPages(deck, fonts).page(0)?.instructions ?? [])
  const lines = (deck: DeckReader): readonly string[] => drawn(deck).flatMap((i) => (i.kind === 'path' && i.stroke !== undefined ? [`${i.path} ${JSON.stringify(i.stroke)}`] : []))
  const grid = (): TryDeck => { const file = blank(); file.does({ edit: 'addTable', slide, position: { x: 100, y: 100, width: 300, height: 90 }, rows: 3, columns: 3, style: 'No Style, No Grid', name: 'Table 1' }); return file }

  it('D09 draws the line that was asked for last between two cells, whichever of the two it was given to', () => {
    const line = [['top', 'bottom', 'B2', 'B1', 'M200 130H300'], ['bottom', 'top', 'B2', 'B3', 'M200 160H300'], ['left', 'right', 'B2', 'A2', 'M200 130V160'], ['right', 'left', 'B2', 'C2', 'M300 130V160']] as const
    for (const [side, other, cells, beside, path] of line) for (const first of [blue, 'none'] as const) {
      const file = grid()
      file.does({ edit: 'setTableCells', table, cells: beside, style: { borders: { [other]: first } } }, { edit: 'setTableCells', table, cells, style: { borders: { [side]: red } } })
      const now = lines(file.deck).filter((l) => l.startsWith(path))
      expect([side, now.length, now[0]?.toLowerCase().includes('ff0000')]).toEqual([side, 1, true])
      expect(lines(readDeck(asFile(file.deck)).deck)).toEqual(lines(file.deck))
      file.does({ edit: 'setTableCells', table, cells, style: { borders: { [side]: 'none' } } })
      expect([side, lines(file.deck).filter((l) => l.startsWith(path))]).toEqual([side, []])
    }
  })
  it('D09 draws a line beside a part of a merged cell only where it was asked for', () => {
    const file = grid()
    file.does({ edit: 'mergeTableCells', table, cells: 'A1:B1', merge: true }, { edit: 'setTableCells', table, cells: 'A1', style: { borders: { bottom: blue } } }, { edit: 'setTableCells', table, cells: 'B2', style: { borders: { top: red } } })
    expect(lines(file.deck).map((l) => [l.split(' {')[0], l.toLowerCase().includes('ff0000')])).toEqual(expect.arrayContaining([['M100 130H200', false], ['M200 130H300', true]]))
  })
  it('D09 makes a table that can be read, without a style: text that fits the rows, words in the middle, no upright lines, a line above the total', () => {
    for (const [count, size] of [[3, 14], [16, 12], [20, 9]] as const) {
      const file = blank(), many = [content[0] ?? [], ...Array.from({ length: count - 1 }, (_, i) => content[1 + (i % rows.length)] ?? [])]
      file.does({ edit: 'addTable', slide, position: { x: 48, y: 110, width: 864 }, content: many, totalRow: true })
      const now = drawn(file.deck), sizes = new Set(now.flatMap((i) => (i.kind === 'glyphs' ? [i.size] : []))), across = now.flatMap((i) => { const at = i.kind === 'path' && i.stroke !== undefined ? /^M\S+ ([\d.]+)([HV])/.exec(i.path) : null; return i.kind === 'path' && at !== null ? [{ y: Number(at[1]), upright: at[2] === 'V', width: i.stroke?.width ?? 0 }] : [] })
      const ys = [...new Set(across.map((l) => l.y))].sort((a, b) => a - b), thick = (y: number | undefined): readonly number[] => [...new Set(across.filter((l) => l.y === y).map((l) => l.width))]
      expect([count, ...sizes, ys.length, across.some((l) => l.upright)]).toEqual([count, size, count + 1, false])
      expect([thick(ys.at(-1)), thick(ys.at(-2)), thick(ys.at(-3))]).toEqual([[1], [1], count === 3 ? [1] : [0.5]])
      expect(ys.at(-1)).toBeLessThan(495)
      expect(now.some((i) => i.kind === 'path' && i.fill !== undefined && /^M48(\.\d+)? 110\S*H912/.test(i.path.replaceAll(/(\.\d\d)\d+/g, '$1')))).toBe(true)
    }
  })
  it('D09 uses the table style that the file of a customer sets as its own', () => {
    const own = changedFile(asFile(blank().deck), (path, xml) => path !== 'ppt/tableStyles.xml' ? xml : '<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{11111111-2222-4333-8444-555555555555}"><a:tblStyle styleId="{11111111-2222-4333-8444-555555555555}" styleName="House"><a:wholeTbl><a:tcTxStyle/><a:tcStyle><a:tcBdr/><a:fill><a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill></a:fill></a:tcStyle></a:wholeTbl></a:tblStyle></a:tblStyleLst>')
    const file = new TryDeck(saveSnapshot(readDeck(own).deck))
    file.does({ edit: 'addTable', slide, position: { x: 48, y: 110, width: 864 }, content })
    expect(JSON.stringify(drawn(file.deck)).toUpperCase()).toContain('ABCDEF')
    expect(isRefusal(file.tries({ edit: 'addTable', slide, position: { x: 48, y: 110, width: 864 }, content, style: 'Nowhere' }))).toBe(true)
  })
})
