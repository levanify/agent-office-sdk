import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { readFormula, storeFormula } from '../calculator/formula-text.ts'
import { isRefusal, ownData } from '@office/core'
import { Comment, Link, Source } from '@office/draw'
import type { Area, StoredFormula } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { SheetParts } from '../model/sheet-parts.ts'
import { OutsideBook } from '../model/workbook.ts'
import { amount } from './lasting.ts'
const readSource = ownData(Source)
const readComment = ownData(Comment)
const readLink = ownData(Link)
const readSheetParts = ownData(SheetParts)
const readOutsideBook = ownData(OutsideBook)

export function richWorkbook(): Workbook {
  const book = writtenWorkbook({
    sheets: {
      Revenue: {
        A1: 'Revenue, $ in millions',
        A2: 'Region',
        B2: 'FY25',
        C2: 'FY26',
        D2: 'Growth',
        A3: 'EMEA',
        B3: 100,
        C3: 110,
        D3: '=C3/B3-1',
        A4: 'AMER',
        B4: 200,
        C4: 230,
        D4: '=C4/B4-1',
        A7: 'Revenue',
        B7: '=SUM(B3:B6)',
        C7: '=SUM(C3:C6)',
        D7: '=C7/$B$7-1',
        A8: 'Cost of sales',
        B8: 40,
        C8: 45,
        A9: 'Operating cost',
        B9: 60,
        C9: 66,
        A11: 'Costs',
        B11: '=SUM(B8:B10)',
        C11: '=SUM(C8:C10)',
        A12: 'Profit',
        B12: '=B7-B11',
        C12: '=C7-C11',
        A14: 'Headcount',
        A15: 'Team',
        B15: 'FY25',
        C15: 'FY26',
        A16: 'Staff',
        B16: 12,
        C16: 14,
        A17: 'Sites',
        B17: 3,
        C17: 3,
        A18: 'People',
        B18: '=SUM(B16:B17)',
        C18: '=SUM(C16:C17)',
        F2: 'Merged heading',
        F4: 'flag',
        G4: true,
        H3: { formula: '=B3:B4*2', kind: 'array', area: 'H3:H4' },
      },
      Deals: {
        A1: 'Company',
        B1: 'Price',
        C1: 'Units',
        D1: 'Value',
        A2: 'Acme',
        B2: 5,
        C2: 10,
        D2: '=B2*C2',
        A3: 'Bolt',
        B3: 7,
        C3: 3,
        D3: '=B3*C3',
        A4: 'Core',
        B4: 2,
        C4: 8,
        D4: '=B4*C4',
        F1: '=SUM(Deals[Value])',
        F2: '=Revenue!C7',
        F3: '=AllRevenue',
        F4: '=IF(B2>4,"high","low")',
        A10: 3,
        B10: 1,
        A11: 1,
        B11: 2,
        A12: 2,
        B12: 3,
        C10: '=A10*10',
        C11: '=A11*10',
        C12: '=A12*10',
      },
      'Q1 Notes': {
        A1: 'Both',
        B1: '=SUM(Revenue:Deals!C3)',
        A3: 1,
        A4: 2,
        A5: 4,
        B3: '=A3+Revenue!B3',
        B4: 'plan',
        C1: '=SUM(Revenue!B3:B9)',
        D1: '=COUNT(Revenue!B:B)+SUM(Revenue!4:4)',
      },
      Input: { A1: 'Locked', A2: 5, B2: 6 },
      Model: {
        A1: 'Price',
        B1: 10,
        A2: 'Units',
        B2: 3,
        A3: 'Value',
        B3: '=B1*B2',
        A4: 'Cost',
        B4: 12,
        A5: 'Margin',
        B5: '=(B3-B4)/B3',
        D1: '=B3',
        E1: 1,
        F1: 2,
        D2: 5,
        D3: 20,
        E2: { formula: '=TABLE(B2,B1)', kind: 'data_table', area: 'E2:F3', saved: 0 },
        A7: { formula: '=[1]Plan!B2', saved: 7 },
        A8: { formula: '=[1]Plan!B2*B2', saved: 21 },
        A9: '=A7+1',
      },
    },
    names: { AllRevenue: 'Revenue!$B$3:$B$6', Rate: '0.05' },
  })
  for (const { id } of book.sheets) book.putPart(id, 'standardWidth', amount(8.428571))
  book.putOutside([readOutsideBook({ number: 1, name: 'Budget.xlsx' })])
  const [revenue, deals, notes, input] = book.sheets
  if (revenue === undefined || deals === undefined || notes === undefined || input === undefined)
    throw new Error('The sheets are there')
  const area = (address: string): Area => {
    const found = book.find(address)
    if (found === undefined) throw new Error(address)
    return found.area
  }
  const formula = (sheet: string, text: string): StoredFormula => {
    const on = book.sheetNamed(sheet),
      read = on === undefined ? undefined : readFormula(text, { book, sheet: on })
    if (read === undefined || isRefusal(read)) throw new Error(text)
    return storeFormula(read)
  }
  const put = (id: SheetId, parts: Readonly<Record<string, unknown>>): void => {
    const sheet = book.sheet(id),
      next = readSheetParts({ ...sheet?.parts, ...parts })
    book.putPart(id, 'merges', next.merges)
    book.putPart(id, 'links', next.links)
    book.putPart(id, 'inputRules', next.inputRules)
    book.putPart(id, 'formatRules', next.formatRules)
    book.putPart(id, 'tables', next.tables)
    book.putPart(id, 'filter', next.filter)
    book.putPart(id, 'notes', next.notes)
    book.putPart(id, 'view', next.view)
    book.putPart(id, 'page', next.page)
    book.putPart(id, 'protection', next.protection)
    book.putPart(id, 'drawings', next.drawings)
    book.putPart(id, 'sparklines', next.sparklines)
  }
  const corner = (address: string, right = 0, down = 0): unknown => {
    const at = area(address)
    return { row: at.fromRow, column: at.fromColumn, right, down }
  }
  put(revenue.id, {
    merges: [area('Revenue!F2:G2'), area('Revenue!F12:G13')],
    links: [{ area: area('Revenue!A8'), to: 'https://example.com/', inside: false }],
    formatRules: [
      {
        id: 'e_1',
        areas: [area('Revenue!B3:C9')],
        priority: 1,
        stop: false,
        kind: 'expression',
        formulas: [formula('Revenue', '=B3>$B$7')],
        stops: [],
        style: { fill: { pattern: 'solid', colour: { theme: 4 } } },
      },
    ],
    inputRules: [
      {
        id: 'e_2',
        areas: [area('Revenue!B16:C17')],
        kind: 'whole',
        compare: 'between',
        first: formula('Revenue', '=0'),
        second: formula('Revenue', '=B$18'),
        blankAllowed: true,
        dropdown: true,
        strict: 'stop',
      },
    ],
    notes: [
      { ...cellOf(area('Revenue!B4')), text: 'Check this', by: 'Ann' },
      { ...cellOf(area('Revenue!A17')), text: 'Two in Spain', by: 'Ann' },
    ],
    view: { ...revenue.parts.view, frozenRows: 2, frozenColumns: 1 },
    page: {
      ...revenue.parts.page,
      printAreas: [area('Revenue!A1:D18')],
      repeatRows: area('Revenue!1:2'),
      rowBreaks: [area('Revenue!A14').fromRow],
    },
    drawings: [
      {
        id: 'g_1',
        anchor: { from: corner('Revenue!F15', 3, 2), to: corner('Revenue!H20', 5, 5), follows: 'both' },
        kind: 'picture',
        name: 'Logo',
      },
      {
        id: 'g_2',
        anchor: { from: corner('Revenue!F21'), to: corner('Revenue!H24'), follows: 'place' },
        kind: 'chart',
        name: 'Chart 1',
      },
    ],
    sparklines: [
      {
        kind: 'line',
        at: area('Revenue!E3'),
        source: formula('Revenue', '=Revenue!B3:C3'),
        colour: { theme: 4 },
        markers: false,
        axis: false,
      },
    ],
  })
  put(deals.id, {
    tables: [
      {
        id: 'b_1',
        name: 'Deals',
        area: area('Deals!A1:D4'),
        headings: true,
        totals: false,
        columns: ['Company', 'Price', 'Units', 'Value'].map((name, i) => ({
          column: area('Deals!A1').fromColumn + i,
          name,
          ...(name === 'Value' ? { formula: formula('Deals', '=B2*C2') } : {}),
        })),
        filter: { area: area('Deals!A1:D4'), columns: [] },
        look: 'TableStyleMedium2',
        firstColumn: false,
        lastColumn: false,
        rowStripes: true,
        columnStripes: false,
      },
    ],
    filter: { area: area('Deals!A10:C12'), columns: [] },
  })
  put(input.id, { protection: { allowed: ['formatCells'] } })
  const bold = { ...book.style(0), font: { ...book.style(0).font, bold: true } },
    percent = { ...book.style(0), numberFormat: readLink(sample).shown },
    rows = revenue
  for (const at of ['A2', 'B2', 'C2', 'D2', 'A7', 'B7', 'C7']) restyle(book, `Revenue!${at}`, book.numberOfStyle(bold))
  for (const at of ['D3', 'D4', 'D7']) restyle(book, `Revenue!${at}`, book.numberOfStyle(percent))
  book.putRowSize(rows.id, area('Revenue!A7').fromRow, {
    size: amount(24),
    hidden: false,
    level: amount(0),
    folded: false,
  })
  for (const at of ['A3', 'A4', 'A5'])
    book.putRowSize(rows.id, area(`Revenue!${at}`).fromRow, { hidden: false, level: amount(1), folded: false })
  book.putColumnSize(rows.id, area('Revenue!A1').fromColumn, {
    size: amount(24),
    hidden: false,
    level: amount(0),
    folded: false,
  })
  const at = (address: string): string => book.anchorFor(address) ?? '',
    when = '2026-12-19T00:00:00.000Z'
  const comment = readComment({
      id: 'm_1',
      at: at('Revenue!C4'),
      by: 'u_1',
      byName: 'Ann',
      when,
      text: 'Is this final?',
      open: true,
      replies: [],
    }),
    link = readLink({ ...sample, at: at('Revenue!B8') }),
    source = readSource({
      id: 'o_1',
      at: at('Revenue!B9'),
      web: 'https://example.com/report',
      by: 'u_1',
      when,
    })
  book.margin.putComment(comment.id, comment)
  book.margin.putLink(link.id, link)
  book.margin.putSource(source.id, source)
  return book
}
const sample = {
  id: 'l_1',
  at: '',
  kind: 'derived_from',
  artifact: 'a_1',
  address: 'Sheet1!A1',
  revision: 1,
  mark: 'x',
  value: 40,
  shown: '0.0%',
  state: 'current',
} as const
const cellOf = ({ fromRow, fromColumn }: Area): { readonly row: number; readonly column: number } => ({
  row: fromRow,
  column: fromColumn,
})
function restyle(book: Workbook, address: string, style: number): void {
  const found = book.find(address),
    cell = found?.sheet.cell(found.area.fromRow, found.area.fromColumn)
  if (found !== undefined && cell !== undefined)
    book.putCell(found.sheet.id, found.area.fromRow, found.area.fromColumn, { ...cell, style })
}
