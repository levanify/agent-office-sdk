import { Result, Schema } from 'effect'
import { readFile } from 'node:fs/promises'
import { Amount, UserText } from '@office/core'
import { loadFonts, type FontBook, type Instruction, type Matrix, type Pages } from '@office/draw'
import { beforeAll, describe, expect, it } from 'vitest'
import { writtenWorkbook, type WrittenCell } from '../calculator/written-workbook.ts'
import { Page } from '../model/sheet-parts.ts'
import { columnKey, rowKey } from '../model/ids.ts'
import { columnLetters } from '../model/address.ts'
import { pagesAt } from '../read/shown-pages.ts'
import { TooMuchToDraw } from './page-breaks.ts'
import { sheetPages, sheetPagesFrom } from './print.ts'

let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
})
const block = (rows: number, columns: number): { readonly [address: string]: WrittenCell } =>
  Object.fromEntries(
    Array.from({ length: rows * columns }, (_, i) => [
      `${columnLetters((i % columns) + 1)}${Math.floor(i / columns) + 1}`,
      i,
    ]),
  )
const area = (fromRow: number, fromColumn: number, toRow: number, toColumn: number): object => ({
  fromRow: rowKey(fromRow),
  fromColumn: columnKey(fromColumn),
  toRow: rowKey(toRow),
  toColumn: columnKey(toColumn),
})
function printed(cells: { readonly [address: string]: WrittenCell }, page: object = {}): Pages {
  const book = writtenWorkbook({ sheets: { Plan: cells } }),
    [sheet] = book.sheets
  if (sheet === undefined) throw new Error('No sheet')
  book.putPart(sheet.id, 'page', Schema.decodeUnknownSync(Page)({ ...sheet.parts.page, ...page }))
  return sheetPages(book, { fonts, date: '19/12/2026' })
}
interface Word {
  readonly of: string | undefined
  readonly text: string
  readonly x: number
  readonly y: number
  readonly size: number
}
function words(instructions: readonly Instruction[], [a, b, c, d, e, f]: Matrix = [1, 0, 0, 1, 0, 0]): readonly Word[] {
  return instructions.flatMap((i): readonly Word[] => {
    if (i.kind === 'clip') return words(i.inside, [a, b, c, d, e, f])
    if (i.kind === 'group') {
      const [g, h, j, k, l, m] = i.matrix
      return words(i.inside, [
        a * g + c * h,
        b * g + d * h,
        a * j + c * k,
        b * j + d * k,
        a * l + c * m + e,
        b * l + d * m + f,
      ])
    }
    const [first] = i.kind === 'glyphs' ? i.glyphs : []
    return i.kind !== 'glyphs' || first === undefined
      ? []
      : [{ of: i.of, text: i.text, x: a * first.x + e, y: d * first.y + f, size: i.size * d }]
  })
}
const on = (pages: Pages, index: number): readonly Word[] => words(pages.page(index)?.instructions ?? [])
const cells = (pages: Pages, index: number): readonly string[] => on(pages, index).flatMap((w) => w.of ?? [])

describe('a sheet on paper', () => {
  it('S16 prints every cell once over all pages, down first and then across', () => {
    const pages = printed(block(120, 14)),
      all = Array.from({ length: pages.count }, (_, i) => cells(pages, i)).flat()
    expect(pages.count).toBe(6)
    expect([all.length, new Set(all).size]).toEqual([120 * 14, 120 * 14])
    expect([cells(pages, 0)[0], cells(pages, 1)[0], cells(pages, 3)[0]]).toEqual([
      'A1',
      `A${Math.floor((841.89 - 1.5 * 72) / 15) + 1}`,
      'K1',
    ])
  })
  it('S16 fits a wide sheet on one page across, and as many down as it takes', () => {
    const pages = printed(block(120, 20), { fitWide: 1, fitTall: 0 }),
      sizes = on(pages, 0).map((w) => w.size)
    expect(cells(pages, 0)).toContain('T1')
    expect(pages.count).toBe(2)
    expect(Math.max(...on(pages, 0).map((w) => w.x))).toBeLessThan(595.28 - 0.7 * 72)
    expect(sizes[0]).toBeLessThan(11)
  })
  it('S16 never makes a small sheet larger to fill the page', () => {
    expect(on(printed(block(2, 2), { fitWide: 1, fitTall: 1 }), 0)[0]?.size).toBe(11)
  })
  it('S16 repeats the headings on every page after the one they stand on', () => {
    const pages = printed(block(120, 3), { repeatRows: area(1, 1, 2, 16384), rowBreaks: [rowKey(10)] })
    expect(cells(pages, 0).at(-1)).toBe('C10')
    expect([...new Set(cells(pages, 1))].slice(0, 7)).toEqual(['A1', 'B1', 'C1', 'A2', 'B2', 'C2', 'A11'])
  })
  it('S16 starts a new page for each print area, and leaves out what is in none', () => {
    const pages = printed(block(20, 8), { printAreas: [area(1, 1, 2, 2), area(5, 4, 6, 4)] })
    expect([cells(pages, 0), cells(pages, 1), pages.count]).toEqual([['A1', 'B1', 'A2', 'B2'], ['D5', 'D6'], 2])
  })
  it('S16 turns the paper, and puts a small sheet in the middle of it', () => {
    const pages = printed({ A1: 'x' }, { landscape: true, centredAcross: true, centredDown: true }),
      [word] = on(pages, 0),
      page = pages.page(0)
    expect([page?.width, page?.height]).toEqual([841.89, 595.28])
    expect(word?.x).toBeCloseTo(841.89 / 2 - 24 + 1.5, 0)
    expect(Math.abs((word?.y ?? 0) - 595.28 / 2)).toBeLessThan(8)
  })
  it('S16 writes header and footer with their codes on every page', () => {
    const pages = printed(block(60, 2), {
      header: Schema.decodeUnknownSync(UserText)('&L&"Arial,Bold"&14Plan&CConfidential&R&A'),
      footer: Schema.decodeUnknownSync(UserText)('&CPage &P of &N&RFish && chips &D'),
    })
    const said = (index: number): string =>
      on(pages, index)
        .filter((w) => w.of === undefined)
        .map((w) => w.text)
        .join('|')
    expect(said(0)).toContain('Confidential')
    expect(said(1).replaceAll('|', '')).toContain('Page 2 of 2')
    expect(said(1).replaceAll('|', '')).toContain('Fish & chips 19/12/2026')
    expect(on(pages, 0).find((w) => w.text === 'Plan')?.size).toBe(14)
    expect(on(pages, 0).find((w) => w.text === 'Plan')?.x).toBeCloseTo(0.7 * 72, 0)
  })
  it('S16 makes the text smaller by the scale that was set', () => {
    expect(on(printed(block(2, 2), { scale: Schema.decodeUnknownSync(Amount)(50) }), 0)[0]?.size).toBe(5.5)
  })
  it('S16 shows row numbers and column letters when asked', () => {
    const said = on(printed(block(2, 2), { headings: true }), 0)
      .filter((w) => w.of === undefined)
      .map((w) => w.text)
    expect(said).toEqual(['A', 'B', '1', '2'])
  })
  it('S16 has no pages for an empty sheet', () => {
    expect(printed({}).count).toBe(0)
  })
  it('S17 carries a long title on to the next page instead of cutting it', () => {
    const pages = printed({
      A1: 'A title that is so long that it needs far more room than there is on one page of paper, and then some more words to be sure of it',
      A2: 1,
    })
    expect([pages.count, cells(pages, 1).includes('A1')]).toEqual([2, true])
  })
  it('S16 refuses to draw more pages than anybody prints [cap:SH-80]', () => {
    const book = writtenWorkbook({ sheets: { Plan: { A1: 1, CZ1048576: 1 } } }),
      message = 'This would take 240306 pages. Choose a smaller range'
    expect(sheetPagesFrom(book, { fonts })).toEqual(Result.fail(new TooMuchToDraw({ message })))
    expect(() => sheetPages(book, { fonts })).toThrow(TooMuchToDraw)
    expect(pagesAt(book, undefined, fonts)).toMatchObject({ refused: 'too_large', message })
  })
})
