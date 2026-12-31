import { Schema } from 'effect'
import { readFile } from 'node:fs/promises'
import { Amount } from '@office/core'
import { loadFonts, type FontBook, type Instruction } from '@office/draw'
import { beforeAll, describe, expect, it } from 'vitest'
import { readFormula, storeFormula } from '../calculator/formula-text.ts'
import { writtenWorkbook, type WrittenCell } from '../calculator/written-workbook.ts'
import type { Area, Result, StoredFormula } from '../model/cell.ts'
import { FormatRule, Sparkline, Table, type SheetParts } from '../model/sheet-parts.ts'
import { CellStyle, plainStyle } from '../model/style.ts'
import type { Workbook } from '../model/open-workbook.ts'
import type { Sheet } from '../model/workbook.ts'
import { SheetMetrics } from './sheet-metrics.ts'
import { viewInstructions, type SheetWindow } from './view.ts'

let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
})
interface Look {
  readonly numberFormat?: string
  readonly font?: object
  readonly fill?: object
  readonly borders?: object
  readonly alignment?: object
}
interface Made {
  readonly book: Workbook
  readonly sheet: Sheet
  readonly area: (address: string) => Area
  readonly formula: (text: string, address: string) => StoredFormula
}
function made(
  cells: { readonly [address: string]: WrittenCell },
  looks: { readonly [address: string]: Look } = {},
): Made {
  const book = writtenWorkbook({ sheets: { One: cells } }),
    [sheet] = book.sheets,
    plain = plainStyle()
  if (sheet === undefined) throw new Error('No sheet')
  const area = (address: string): Area => {
    const found = book.find(address)
    if (found === undefined) throw new Error(address)
    return found.area
  }
  for (const [address, look] of Object.entries(looks)) {
    const { fromRow, fromColumn } = area(address),
      had = sheet.cell(fromRow, fromColumn) ?? {
        typed: null,
        rich: undefined,
        formula: undefined,
        result: undefined,
        spilledFrom: undefined,
        style: 0,
      }
    const style = Schema.decodeUnknownSync(CellStyle)({
      ...plain,
      ...look,
      font: { ...plain.font, ...look.font },
      alignment: { ...plain.alignment, ...look.alignment },
    })
    book.putCell(sheet.id, fromRow, fromColumn, { ...had, style: book.numberOfStyle(style) })
  }
  const formula = (text: string, address: string): StoredFormula => {
    const row = book.find(address)?.box.fromRow ?? 1,
      read = readFormula(text, { book, sheet, row })
    if ('refused' in read) throw new Error(read.message)
    return storeFormula(read)
  }
  return { book, sheet, area, formula }
}
const put = <Name extends 'formatRules' | 'merges' | 'sparklines' | 'tables' | 'view'>(
  { book, sheet }: Made,
  name: Name,
  next: SheetParts[Name],
): void => {
  book.putPart(sheet.id, name, next)
}
const settled = ({ book, sheet, area }: Made, address: string, result: Result): void => {
  const at = area(address)
  book.putResult(sheet.id, at.fromRow, at.fromColumn, result)
}

interface Seen {
  readonly kind: Instruction['kind']
  readonly of: string | undefined
  readonly text: string
  readonly left: number
  readonly right: number
  readonly y: number
  readonly colour: string
  readonly bold: boolean
  readonly size: number
}
function flat(instructions: readonly Instruction[], x = 0, y = 0): readonly Seen[] {
  return instructions.flatMap((i): readonly Seen[] => {
    const none = { of: 'of' in i ? i.of : undefined, text: '', left: x, right: x, y, colour: '', bold: false, size: 0 }
    switch (i.kind) {
      case 'clip':
        return flat(i.inside, x, y)
      case 'group':
        return flat(i.inside, x + i.matrix[4], y + i.matrix[5])
      case 'glyphs':
        return [
          {
            ...none,
            kind: i.kind,
            text: i.text,
            left: x + Math.min(...i.glyphs.map((g) => g.x)),
            right: x + Math.max(...i.glyphs.map((g) => g.x + g.advance)),
            y: y + (i.glyphs[0]?.y ?? 0),
            colour: i.colour,
            bold: i.font.bold,
            size: i.size,
          },
        ]
      case 'path':
        return [
          {
            ...none,
            kind: i.kind,
            colour: i.fill?.kind === 'solid' ? i.fill.colour : (i.fill?.kind ?? i.stroke?.colour ?? ''),
            size: i.stroke?.width ?? 0,
          },
        ]
      case 'picture':
      case 'link':
        return [{ ...none, kind: i.kind }]
    }
  })
}
const usual: SheetWindow = { left: 0, top: 0, width: 480, height: 300 }
const seen = ({ book, sheet }: Made, window = usual, metrics = new SheetMetrics(book, sheet, fonts)): readonly Seen[] =>
  flat(viewInstructions(book, sheet, window, metrics))
const textIn = (all: readonly Seen[], of: string): string =>
  all
    .filter((s) => s.of === of)
    .map((s) => s.text)
    .join('')
const wordsAt = (all: readonly Seen[], of: string): Seen => {
  const found = all.find((s) => s.of === of && s.text.trim() !== '')
  if (found === undefined) throw new Error(`Nothing is written in ${of}`)
  return found
}
const has = (all: readonly Seen[], colour: string): boolean => all.some((s) => s.kind === 'path' && s.colour === colour)

describe('what a cell shows', () => {
  it('S06 shows #### when a number has no room, and never a part of the number', () => {
    const view = seen(
      made({ A1: 123_456_789_012.25, B1: 0.333333333333, C1: 'x' }, { A1: { numberFormat: '#,##0.00' } }),
    )
    expect(textIn(view, 'A1')).toMatch(/^#+$/)
    expect(textIn(view, 'B1')).toMatch(/^0\.3{5,8}$/)
  })
  it('S06 fits eight digits in a usual column of Calibri 11, and not nine', () => {
    const whole = { numberFormat: '0' },
      view = seen(made({ A1: 12_345_678, A2: 123_456_789, A3: 123_456_789 }, { A1: whole, A2: whole }))
    expect([textIn(view, 'A1'), textIn(view, 'A2').replaceAll('#', ''), textIn(view, 'A3')]).toEqual([
      '12345678',
      '',
      '1.23E+08',
    ])
  })
  it('S07 puts text that reads from the right on the right, when nothing else is said', () => {
    const view = seen(made({ A1: 'שלום', B1: 'x' }))
    expect(wordsAt(view, 'A1').right).toBeGreaterThan(43)
  })
  it('S07 puts numbers right, text left, and true in the middle', () => {
    const view = seen(made({ A1: 12, B1: 'left', C1: true }))
    expect(wordsAt(view, 'A1').right).toBeGreaterThan(44)
    expect(wordsAt(view, 'B1').left).toBeLessThan(51)
    const { left, right } = wordsAt(view, 'C1')
    expect((left + right) / 2).toBeCloseTo(120, 0)
  })
  it('S17 lets a long text run over empty cells, and stops it at a filled one', () => {
    const long = 'A long text that needs three cells',
      free = seen(made({ A1: long, A2: long, B2: 1 }))
    const clipped = viewInstructions(...viewOf(made({ A2: long, B2: 1 }))),
      open = wordsAt(free, 'A1')
    expect(open.right).toBeGreaterThan(144)
    expect(clipsAround(clipped, 'A2').some((path) => path.includes('48') || path.includes('47'))).toBe(true)
  })
  it('S07 brackets and lines up negatives as the format says, in its colour', () => {
    const view = seen(
      made(
        { A1: -12.5, A2: 12.5 },
        { A1: { numberFormat: '#,##0.0_);[Red](#,##0.0)' }, A2: { numberFormat: '#,##0.0_);[Red](#,##0.0)' } },
      ),
    )
    expect([textIn(view, 'A1'), wordsAt(view, 'A1').colour]).toEqual(['(12.5)', '#FF0000'])
    expect(textIn(view, 'A2').trim()).toBe('12.5')
  })
  it('S04 marks a result that may be old, and shows no number when there is none', () => {
    const book = made({ A1: '=1+1', A2: '=1+2' })
    settled(book, 'A1', { state: 'may_be_old', lastKnown: 2 })
    settled(book, 'A2', { state: 'missing' })
    const view = seen(book)
    expect([textIn(view, 'A1'), textIn(view, 'A2')]).toEqual(['2', ''])
    expect([has(view, '#E08A00'), has(view, '#C42B1C')]).toEqual([true, true])
  })
})
const viewOf = ({ book, sheet }: Made): Parameters<typeof viewInstructions> => [
  book,
  sheet,
  usual,
  new SheetMetrics(book, sheet, fonts),
]
function clipsAround(
  instructions: readonly Instruction[],
  of: string,
  around: readonly string[] = [],
): readonly string[] {
  for (const i of instructions) {
    if (i.kind === 'glyphs' && i.of === of) return around
    if (i.kind !== 'clip' && i.kind !== 'group') continue
    const found = clipsAround(i.inside, of, i.kind === 'clip' ? [...around, i.path] : around)
    if (found.length > 0) return found
  }
  return []
}

describe('borders, merged cells and panes', () => {
  it('S07 draws the stronger of two lines that meet', () => {
    const view = seen(
      made(
        {},
        {
          A1: { borders: { right: { kind: 'thin', colour: { rgb: '#FF0000' } } } },
          B1: { borders: { left: { kind: 'thick', colour: { rgb: '#0000FF' } } } },
        },
      ),
    )
    expect([has(view, '#0000FF'), has(view, '#FF0000')]).toEqual([true, false])
  })
  it('S17 writes a merged cell once, in the middle of all its cells', () => {
    const book = made({ A1: 'Title' }, { A1: { alignment: { across: 'center' } } })
    put(book, 'merges', [book.area('A1:D2')])
    const view = seen(book),
      { left, right } = wordsAt(view, 'A1')
    expect(view.filter((s) => s.text === 'Title')).toHaveLength(1)
    expect((left + right) / 2).toBeCloseTo(96, 0)
  })
  it('R01 keeps frozen rows and columns in place while the rest moves', () => {
    const book = made({ A1: 'corner', C1: 'top', A40: 'side', C40: 'inside' })
    put(book, 'view', {
      ...book.sheet.parts.view,
      frozenRows: Schema.decodeUnknownSync(Amount)(1),
      frozenColumns: Schema.decodeUnknownSync(Amount)(1),
    })
    const still = seen(book),
      moved = seen(book, { ...usual, left: 48, top: 400 })
    expect([wordsAt(moved, 'A1').left, wordsAt(moved, 'A1').y]).toEqual([
      wordsAt(still, 'A1').left,
      wordsAt(still, 'A1').y,
    ])
    expect(wordsAt(moved, 'C1').left).toBeCloseTo(wordsAt(still, 'C1').left - 48, 6)
    expect(wordsAt(moved, 'C40').left).toBeCloseTo(wordsAt(moved, 'C1').left, 0)
    expect(moved.some((s) => s.of === 'A40')).toBe(true)
  })
  it('R01 finds the cell under any point that it drew', () => {
    const { book, sheet } = made({}),
      metrics = new SheetMetrics(book, sheet, fonts)
    expect(metrics.spotAt(47.9, 14.9)).toEqual({ row: 1, column: 1 })
    expect(metrics.spotAt(48, 15)).toEqual({ row: 2, column: 2 })
  })
  it('R04 gives back the same drawing objects for cells that did not change', () => {
    const book = made({ A1: 'same', A2: 'same too' }),
      metrics = new SheetMetrics(book.book, book.sheet, fonts),
      glyphs = (): readonly Instruction[] => onlyGlyphs(viewInstructions(book.book, book.sheet, usual, metrics))
    const before = glyphs(),
      after = glyphs()
    expect(before).toHaveLength(2)
    expect(after.every((g, i) => g === before[i])).toBe(true)
  })
})
const onlyGlyphs = (all: readonly Instruction[]): readonly Instruction[] =>
  all.flatMap((i) => (i.kind === 'glyphs' ? [i] : i.kind === 'clip' || i.kind === 'group' ? onlyGlyphs(i.inside) : []))

describe('looks that follow the values', () => {
  const rule = (more: object): FormatRule =>
    Schema.decodeUnknownSync(FormatRule)({
      id: 'e_1',
      areas: [],
      priority: 1,
      stop: false,
      formulas: [],
      stops: [],
      ...more,
    })
  it('S14 colours by a formula that moves with the cell, as in Excel', () => {
    const book = made({ A1: 1, A2: 5, A3: 9, B1: 4, B2: 4, B3: 4 })
    put(book, 'formatRules', [
      rule({
        kind: 'expression',
        areas: [book.area('A1:A3')],
        formulas: [book.formula('=IF($A1>$B1,SUM(A$1:A1)>3,FALSE)', 'A1')],
        style: { fontColour: { rgb: '#C00000' }, font: { bold: true } },
      }),
    ])
    const view = seen(book)
    expect(['A1', 'A2', 'A3'].map((a) => `${wordsAt(view, a).colour} ${wordsAt(view, a).bold}`)).toEqual([
      '#000000 false',
      '#C00000 true',
      '#C00000 true',
    ])
  })
  it('S14 leaves a rule out and says so, when its formula cannot be worked out', () => {
    const book = made({ A1: 1 })
    put(book, 'formatRules', [
      rule({
        kind: 'expression',
        areas: [book.area('A1')],
        formulas: [book.formula('=WEBSERVICE("x")="y"', 'A1')],
        style: { fontColour: { rgb: '#C00000' } },
      }),
    ])
    const metrics = new SheetMetrics(book.book, book.sheet, fonts),
      view = seen(book, usual, metrics)
    expect(wordsAt(view, 'A1').colour).toBe('#000000')
    expect(metrics.notExact.join()).toContain('conditional format')
  })
  it('S14 mixes the colours of a scale between its two ends', () => {
    const book = made({ A1: 0, A2: 50, A3: 100 })
    put(book, 'formatRules', [
      rule({
        kind: 'colorScale',
        areas: [book.area('A1:A3')],
        stops: [
          { at: 'min', colour: { rgb: '#000000' } },
          { at: 'max', colour: { rgb: '#FFFFFF' } },
        ],
      }),
    ])
    const view = seen(book)
    expect(['#000000', '#808080', '#FFFFFF'].map((c) => has(view, c))).toEqual([true, true, true])
  })
  it('S14 stops at a rule that says stop, and keeps the first of two that disagree', () => {
    const book = made({ A1: 5 }),
      over = (n: number): StoredFormula => book.formula(`=${n}`, 'A1'),
      more = (priority: number, rgb: string, stop: boolean): FormatRule =>
        rule({
          id: `e_${priority}`,
          kind: 'cellIs',
          compare: 'greaterThan',
          areas: [book.area('A1')],
          priority,
          stop,
          formulas: [over(1)],
          style: { fontColour: { rgb } },
        })
    put(book, 'formatRules', [
      more(2, '#00FF00', false),
      more(1, '#FF0000', true),
      { ...more(3, '#0000FF', false), style: { font: { bold: true } } },
    ])
    expect([wordsAt(seen(book), 'A1').colour, wordsAt(seen(book), 'A1').bold]).toEqual(['#FF0000', false])
  })
  it('S14 draws a small chart in its cell', () => {
    const book = made({ A1: 1, B1: 3, C1: -2 })
    put(book, 'sparklines', [
      Schema.decodeUnknownSync(Sparkline)({
        kind: 'column',
        at: book.area('D1'),
        source: book.formula('=A1:C1', 'D1'),
        colour: { rgb: '#336699' },
        negative: { rgb: '#CC3300' },
        markers: false,
        axis: false,
      }),
    ])
    expect([has(seen(book), '#336699')]).toEqual([true])
  })
  it('S10 gives a table its heading, under what the cell says itself', () => {
    const book = made(
      { A1: 'Name', A2: 'a', A3: 'b' },
      { A3: { fill: { pattern: 'solid', colour: { rgb: '#FFFF00' } } } },
    )
    put(book, 'tables', [
      Schema.decodeUnknownSync(Table)({
        id: 'b_1',
        name: 'T',
        area: book.area('A1:A3'),
        headings: true,
        totals: false,
        columns: [{ column: book.area('A1').fromColumn, name: 'Name' }],
        look: 'TableStyleMedium2',
        firstColumn: false,
        lastColumn: false,
        rowStripes: true,
        columnStripes: false,
      }),
    ])
    const view = seen(book)
    expect([wordsAt(view, 'A1').bold, wordsAt(view, 'A2').bold, has(view, '#FFFF00')]).toEqual([true, false, true])
  })
  it('S14 works a rule out again after a change', () => {
    const book = made({ A1: 1, B1: 4 }),
      at = book.area('B1')
    put(book, 'formatRules', [
      rule({
        kind: 'expression',
        areas: [book.area('A1')],
        formulas: [book.formula('=SUM($B$1:$B$2)>5', 'A1')],
        style: { fontColour: { rgb: '#C00000' } },
      }),
    ])
    const metrics = new SheetMetrics(book.book, book.sheet, fonts),
      before = wordsAt(seen(book, usual, metrics), 'A1').colour
    book.book.putCell(book.sheet.id, at.fromRow, at.fromColumn, {
      typed: 9,
      rich: undefined,
      formula: undefined,
      result: undefined,
      spilledFrom: undefined,
      style: 0,
    })
    metrics.changed('cells')
    expect([before, wordsAt(seen(book, usual, metrics), 'A1').colour]).toEqual(['#000000', '#C00000'])
  })
})
