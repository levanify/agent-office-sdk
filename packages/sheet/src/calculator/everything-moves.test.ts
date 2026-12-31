import { Schema } from 'effect'
import { UserText } from '@office/core'
import { describe, expect, it } from 'vitest'
import { columnLetters } from '../model/address.ts'
import { randomFrom, type Random } from '../changing/random-edits.ts'
import { openSnapshot, saveSnapshot } from '../file/snapshot.ts'
import { shownValue, type Cell } from '../model/cell.ts'
import { TableId } from '../model/ids.ts'
import type { Workbook } from '../model/open-workbook.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { asksBesideCells, changeBeside, type Change } from './moving-beside-cells.ts'
import { startCalculating } from './start-calculating.ts'
import { catchUp, putResults, settleWorkbook } from './settle.ts'
import { WorkedWorkbook } from './worked-workbook.ts'
import { writeCell, writtenWorkbook, type WrittenCell } from './written-workbook.ts'

const now = { now: '2026-12-19T11:00:00', fresh: 'no' } as const,
  dayAfter = (days: number) => ({ now: `2026-12-${19 + (days % 12)}T11:00:00`, fresh: 'day' }) as const,
  rows = 8,
  letters = ['A', 'B', 'C', 'D'] as const,
  meanings = ['S!$A$2', 'S!$A$1:$B$3', 'T!$B$2:$B$4', '=S!$B$1*2', '=INDIRECT("S!A3")', '=Pick+1']
const given = (formula: string, area: string): WrittenCell => ({ formula, kind: 'data_table', area })
const start: { readonly [sheet: string]: { readonly [address: string]: WrittenCell } } = {
  S: {
    A1: 2,
    A2: 3,
    A3: 4,
    B1: 1,
    G1: '=C1',
    H1: '=SUM(D1:D4)',
    F2: 1,
    F3: 3,
    F4: 0,
    G2: given('=TABLE(,A1)', 'G2:H4'),
    G6: '=C2',
    H6: 2,
    I6: 5,
    G7: 1,
    G8: 4,
    H7: given('=TABLE(A2,A1)', 'H7:I8'),
  },
  T: { A1: 'item', B1: 'kg', A2: 'fig', B2: 5, A3: 'pear', B3: 7, A4: 'fig', B4: 11 },
  U: { A1: 100, A2: 200 },
}
function opened(precise: boolean): Workbook {
  const book = writtenWorkbook({
    sheets: { S: {}, T: {}, U: {} },
    names: { Pick: '=S!$A$2', Block: '=S!$A$1:$B$3', Rate: '=S!$A$1' },
    calculation: { precisionAsShown: precise },
  })
  const place = book.find('T!A1:B4'),
    keys = [1, 2].map((c) => place?.sheet.columns.keyAt(c))
  if (place === undefined) throw new Error('T is there')
  book.putPart(place.sheet.id, 'tables', [
    {
      id: Schema.decodeUnknownSync(TableId)('b_1'),
      name: Schema.decodeUnknownSync(UserText)('Prices'),
      area: place.area,
      columns: keys.flatMap((column, i) =>
        column === undefined ? [] : [{ column, name: Schema.decodeUnknownSync(UserText)(['item', 'kg'][i] ?? '') }],
      ),
      headings: true,
      totals: false,
      firstColumn: false,
      lastColumn: false,
      rowStripes: false,
      columnStripes: false,
    },
  ])
  for (const [sheet, cells] of Object.entries(start))
    for (const [address, cell] of Object.entries(cells)) writeCell(book, sheet, address, cell)
  return book
}
function changeFrom(random: Random): Change {
  const pick = <T>(list: readonly T[], or: T): T => list[random(list.length)] ?? or,
    cell = (): string => `${pick(letters, 'A')}${random(rows) + 1}`,
    input = (): string => `A${random(3) + 1}`,
    kind = random(16)
  if (kind > 11) return changeBeside(random)
  if (kind === 0)
    return (book) => {
      const names = book.names,
        name = pick(['Pick', 'Block'], 'Pick'),
        means = pick(
          meanings.filter((m) => name !== 'Pick' || !m.includes('Pick')),
          'S!$A$2',
        ),
        other = writtenWorkbook({
          sheets: { S: {}, T: {}, U: {} },
          names: { Pick: '=1', [name]: means.startsWith('=') ? means : `=${means}` },
        }).names.find((n) => n.name === name)
      book.putNames(names.map((n) => (n.name === name && other !== undefined ? other : n)))
      return () => {
        book.putNames(names)
      }
    }
  const formulas = [
    `=${cell()}*${input()}`,
    `=SUM(${cell()}:${cell()})`,
    `=SUM(A1:A3)+SUM(INDIRECT("A1:A"&IF(${input()}>2,3,2)))`,
    `=IF(${input()}>2,INDIRECT("${cell()}"),0)`,
    `=SUM(OFFSET(A1,0,0,MAX(1,MIN(4,${input()})),2))+SUM(A1:B2)`,
    `=SEQUENCE(MAX(1,MIN(3,N(${input()}))),1,${input()})`,
    `=SUM(${cell()}#)`,
    '=SUM(Prices[kg])',
    '=SUM(Prices)',
    `=SUMIFS(Prices[kg],Prices[item],"fig")*${input()}`,
    `=SUM(S:U!A1:A${random(3) + 1})`,
    '=SUM(Block)+Pick',
    '=COUNT(Block)',
    `=IF(${input()}>3,Pick,${cell()})`,
    '=SUM(G2:H4)',
    '=H8+I7',
    ...asksBesideCells(cell(), input()),
    `=${input()}/3`,
    `=IFERROR(${cell()}/${cell()},-1)`,
  ]
  const typed = kind < 5,
    [sheet, address] =
      random(6) === 0
        ? ['T', pick(['B2', 'B3', 'A3', 'B4'], 'B2')]
        : random(8) === 0
          ? ['U', input()]
          : random(6) === 0
            ? ['S', pick(['F2', 'F3', 'G7', 'G8', 'H6'], 'F2')]
            : ['S', typed && random(2) === 0 ? input() : cell()]
  const content: WrittenCell | undefined =
    sheet === 'T' && address === 'A3'
      ? pick(['fig', 'pear'], 'fig')
      : typed || sheet !== 'S' || /[FGH]/.test(address)
        ? random(6) + random(3) / 3
        : kind === 5
          ? undefined
          : kind === 6
            ? 'x'
            : pick(formulas, '=1')
  const numberFormat = Schema.decodeUnknownSync(UserText)(pick(['0.0', '0', 'General', '0.00%'], '0.0'))
  return (book) => {
    const found = book.find(`${sheet}!${address}`)
    if (found === undefined) throw new Error(`There is no ${address}`)
    const {
        sheet: { id },
        area: { fromRow: row, fromColumn: column },
      } = found,
      old = found.sheet.cell(row, column)
    if (kind === 11 && old !== undefined)
      book.putCell(id, row, column, { ...old, style: book.numberOfStyle({ ...book.style(0), numberFormat }) })
    else {
      writeCell(book, sheet, address, content)
      const now = found.sheet.cell(row, column)
      if (now !== undefined) book.putCell(id, row, column, { ...now, style: old?.style ?? 0 })
    }
    return () => {
      book.putCell(id, row, column, old)
    }
  }
}
const cellsOf = (book: WorkbookReader): readonly Cell[] =>
  book.sheets.flatMap((sheet) =>
    [...sheet.filledRows]
      .sort(([a], [b]) => a - b)
      .flatMap(([, line]) => [...line].sort(([a], [b]) => a - b).map(([, cell]) => cell)),
  )
const answers = (book: WorkbookReader): readonly string[] =>
  book.sheets
    .flatMap((sheet) =>
      [...sheet.filledRows].flatMap(([row, line]) =>
        [...line].flatMap(([column, cell]) =>
          cell.formula === undefined && cell.spilledFrom === undefined
            ? []
            : [
                `${sheet.name}!${columnLetters(sheet.columns.positionOf(column) ?? 0)}${sheet.rows.positionOf(row) ?? 0} ${JSON.stringify(shownValue(cell))} ${cell.result?.state ?? ''}`,
              ],
        ),
      ),
    )
    .sort()
const apart = (one: readonly string[], other: readonly string[]): readonly string[] => [
  ...one.filter((a) => !other.includes(a)).map((a) => `- ${a}`),
  ...other.filter((a) => !one.includes(a)).map((a) => `+ ${a}`),
]
function workedAfresh(book: Workbook): readonly string[] {
  const copy = openSnapshot(saveSnapshot(book))
  startCalculating(copy)
  copy.putCalculation(copy.calculation)
  settleWorkbook(copy, now)
  return answers(copy)
}

describe('everything that can move at once', () => {
  it.each(Array.from({ length: 10 }, (_, i) => i))(
    'N02 N11 S15 gives after each edit and undo what a full calculation gives (%i of 10)',
    (part) => {
      for (let seed = part * 12 + 1; seed <= part * 12 + 12; seed++) {
        const random = randomFrom(seed * 104_729),
          { book, calculator } = new WorkedWorkbook(opened(seed % 3 === 0))
        book.putCalculation(book.calculation)
        settleWorkbook(book, now)
        for (let i = 0; i < 40; i++) {
          catchUp(book)
          const change = changeFrom(random),
            before = answers(book),
            takeBack = change(book),
            settled = settleWorkbook(book, random(6) === 0 ? dayAfter(i) : now)
          if (calculator.loops().length > 0 || random(4) === 0) {
            if (settled !== undefined) putResults(book, settled.before)
            takeBack()
            expect({ seed, i, undone: apart(before, answers(book)) }).toEqual({ seed, i, undone: [] })
            continue
          }
          if (
            cellsOf(book).some((cell) => {
              const value = shownValue(cell)
              return typeof value === 'object' && value?.error === '#SPILL!'
            })
          )
            continue
          expect({ seed, i, wrong: apart(workedAfresh(book), answers(book)) }).toEqual({ seed, i, wrong: [] })
        }
      }
    },
  )
})
