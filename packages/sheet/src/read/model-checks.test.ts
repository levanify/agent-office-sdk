import { isRefusal } from '@office/core'
import { describe, expect, it } from 'vitest'
import { fromFile, openSheet } from '../changing/on-the-rich-workbook.ts'
import type { ModelCheck } from './model-checks.ts'
import { readSheet } from './read-workbook.ts'

type Row = readonly (string | number)[]
const letters = 'ABCDEFGH',
  rowsOf = (rows: readonly Row[]): string =>
    rows
      .map(
        (row, r) =>
          `<row r="${r + 1}">${row
            .map((value, c) => {
              const at = `r="${letters[c] ?? ''}${r + 1}"`
              return typeof value === 'number'
                ? `<c ${at}><v>${value}</v></c>`
                : value.startsWith('=')
                  ? `<c ${at}><f>${value.slice(1)}</f></c>`
                  : value === ''
                    ? ''
                    : `<c ${at} t="str"><v>${value.replaceAll('&', '&amp;')}</v></c>`
            })
            .join('')}</row>`,
      )
      .join('')
const across = (label: string, formula: (column: string, before: string) => string | number): Row => [
  label,
  ...Array.from('BCDEF', (c, i) => formula(c, letters[i] ?? '')),
]
const years = across('', () => 0).map((_v, i) => (i === 0 ? 'USD m' : `FY${2024 + i}`))
const flow = (
  cash: (column: string) => string | number,
  costs: Row = across('Operating costs', () => -60),
): readonly Row[] => [
  years,
  across('Revenue', () => 100),
  costs,
  across('Net change in cash', (c) => `=${c}2+${c}3`),
  across('Closing cash balance', cash),
]
const balance = (debt: Row): readonly Row[] => [
  years,
  across('Cash and cash equivalents', (c) => `='Cash flow'!${c}5`),
  across('Property', () => 50),
  across('Total assets', (c) => `=${c}2+${c}3`),
  debt,
  across("Shareholders' equity", (c) => `='Cash flow'!${c}5`),
  across('Total liabilities and equity', (c) => `=${c}5+${c}6`),
]
const debt = across('Debt', () => 50),
  running = (c: string): string => (c === 'B' ? '=B4' : `=${letters[letters.indexOf(c) - 1] ?? ''}5+${c}4`)
const checksIn = (
  one: readonly Row[],
  two: readonly Row[],
): { readonly checks: readonly ModelCheck[]; readonly notes: string } => {
  const file: ReturnType<typeof openSheet> = fromFile({
      sheets: [
        { name: 'Cash flow', rows: rowsOf(one) },
        { name: 'Balance sheet', rows: rowsOf(two) },
      ],
    }),
    found = readSheet(file.reader, { what: 'checks', place: undefined, after: undefined, limit: 100, role: 'editor' })
  if (isRefusal(found)) throw new Error(found.message)
  return { checks: found.checks ?? [], notes: found.notes?.join(' ') ?? '' }
}
const failing = (checks: readonly ModelCheck[]): readonly (readonly [string, string])[] =>
  checks.filter((c) => !c.passes).map((c) => [c.kind, c.place])

describe('checks of a financial model', () => {
  it('F11 finds that a balance sheet balances and that cash ties to the cash flow', () => {
    const { checks, notes } = checksIn(flow(running), balance(debt))
    expect(checks.map((c) => [c.kind, c.passes])).toEqual([
      ['balance', true],
      ['cash', true],
    ])
    expect(notes).toContain('Nothing to look at was found')
  })
  it('F11 says in which years a balance sheet does not balance and by how much', () => {
    const { checks } = checksIn(flow(running), balance(debt.with(3, 57)))
    expect(checks.find((c) => c.kind === 'balance')).toMatchObject({ passes: false, place: "'Balance sheet'!D4" })
    expect(checks.find((c) => c.kind === 'balance')?.says).toContain('4 of 5 columns only')
    expect(checks.find((c) => c.kind === 'balance')?.says).toContain('D4 by -7')
  })
  it('F11 finds cash that does not tie, typed over a row of formulas', () => {
    const two = balance(debt)
    const { checks } = checksIn(
      flow(running),
      two.map((row, r) => (r === 1 ? row.with(4, 999) : row)),
    )
    expect(failing(checks)).toEqual([
      ['balance', "'Balance sheet'!E4"],
      ['cash', "'Balance sheet'!E2"],
      ['differs', "'Balance sheet'!E2"],
    ])
  })
  it('F11 ties cash to the cash flow above it on the same sheet, not to that of another sheet', () => {
    const summary = [
      years,
      across('Closing cash balance', () => 900),
      across('Cash and cash equivalents', (c) => `=${c}2`),
      across('Total assets', (c) => `=${c}3`),
    ]
    const { checks } = checksIn(flow(running), summary)
    expect(checks.filter((c) => c.kind === 'cash').map((c) => c.passes)).toEqual([true])
  })
  it('F11 does not compare the cash of years with that of months', () => {
    const months = ['USD m', 'Jan 2025', 'Feb 2025', 'Mar 2025', 'Apr 2025', 'May 2025'],
      { checks } = checksIn(flow(running).with(0, months), balance(debt))
    expect(checks.map((c) => c.kind)).toEqual(['balance'])
  })
  it('F11 finds a cost with the wrong sign and costs that follow two ways', () => {
    const odd = checksIn(flow(running, ['Operating costs', -60, -60, 60, -60, -60]), balance(debt))
    expect(failing(odd.checks)).toEqual([['sign', "'Cash flow'!D3"]])
  })
  it('F11 finds a profit that adds a positive cost, and a total of costs with different signs', () => {
    const wrong = checksIn(
      [...flow(running), across('Marketing expense', () => 5), across('Operating profit', (c) => `=SUM(${c}2,${c}6)`)],
      balance(debt),
    )
    expect(wrong.checks.find((c) => c.kind === 'sign')).toMatchObject({
      place: "'Cash flow'!B7",
      says: '"operating profit" adds "marketing expense" on row 6 to revenue instead of taking it off',
    })
    const mixed = checksIn(
      [...flow(running), across('Marketing expense', () => 5), across('Total spending', (c) => `=${c}3+${c}6`)],
      balance(debt),
    )
    expect(mixed.checks.find((c) => c.kind === 'sign')?.says).toContain('"operating costs" on row 3 below zero')
  })
  it('F11 finds typed numbers in formulas and in the middle of a row, and a check that the workbook fails', () => {
    const { checks } = checksIn(
      [
        ...flow(running),
        ['Growth', '=B2*1.07', '=C2*2', '=D2*2', '=E2*2', '=F2*2'],
        ['Tax', '=B2/B4', 3, 4, '=E2/E4', '=F2/F4'],
        ['Balance check', 0, 0, 2, 0, 0],
      ],
      balance(debt),
    )
    expect(failing(checks)).toEqual(
      expect.arrayContaining([
        ['own_check', "'Cash flow'!D8"],
        ['number_in_formula', "'Cash flow'!B6"],
        ['differs', "'Cash flow'!C7:D7"],
      ]),
    )
  })
  it('F11 does not take two formulas in turn for a mistake, and still finds the one that breaks a row', () => {
    const turns = [
        years,
        across('Price', () => 2),
        ['Shown', '=B2', '=C2/7', '=D2', '=E2/7', '=F2'],
        ['Sum', '=B2*2', '=C2*2', '=D2*3', '=E2*2', '=F2*2'],
      ],
      { checks } = checksIn(turns, balance(debt))
    expect(checks.filter((c) => c.kind === 'differs').map((c) => c.place)).toEqual(["'Cash flow'!D4"])
  })
  it('F11 says once what a whole block of rows has in common', () => {
    const grown = (label: string): Row => across(label, (c) => `=${c}2*1.07`)
    const { checks } = checksIn([...flow(running), grown('North'), grown('South'), grown('West')], balance(debt))
    expect(checks.filter((c) => c.kind === 'number_in_formula')).toMatchObject([
      { place: "'Cash flow'!B6:F8", value: '1.07' },
    ])
  })
  it('F11 leaves the tolerance of a check alone', () => {
    const { checks } = checksIn([...flow(running), ['Tolerance of the checks', 0.5]], balance(debt))
    expect(failing(checks)).toEqual([])
  })
  it('F11 leaves positions in a text alone, and finds a number that a condition gives', () => {
    const { checks } = checksIn(
      [
        ...flow(running),
        ['Code', '=MID("Series 20 A",FIND("e",A1)+3,20)'],
        ['Term', '=IF(B2=1,1,10)'],
        ['Price', '=LEN(MID("abc",2+3,9))*7'],
      ],
      balance(debt),
    )
    expect(checks.filter((c) => c.kind === 'number_in_formula').map((c) => [c.place, c.value])).toEqual([
      ["'Cash flow'!B7", '10'],
      ["'Cash flow'!B8", '7'],
    ])
  })
})
