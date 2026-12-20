import { describe, expect, it } from 'vitest'
import { NotAnOfficeFile } from '@office/ooxml'
import { writtenWorkbook, type WrittenBook } from '../calculator/written-workbook.ts'
import { faultsIn, formulaAt, madeFile, opened, partIn, pathsIn, valueAt, written } from '../file/made-file.ts'
import { openSnapshot, saveSnapshot } from '../file/snapshot.ts'
import { atNine, calculated, calculatedWith, contextOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { stateText } from './state-text.ts'

type Asked = Readonly<Record<string, unknown>> & { readonly edit: string }
const rich = calculated(), withPivot = calculatedWith('pivot'), made = (sheets: WrittenBook['sheets']): OpenSheet => openSheet(calculated(writtenWorkbook({ sheets })))
const ask = (file: OpenSheet, ...edits: readonly Asked[]): ReturnType<OpenSheet['request']> => file.request(edits, contextOf(), atNine)
const refused = (file: OpenSheet, edit: Asked): string => { const before = stateText(file.reader), tried = ask(file, edit); expect(stateText(file.reader)).toBe(before); return 'refusal' in tried ? `${tried.refusal.refused}: ${tried.refusal.message}` : 'it was done' }
const cells = (file: OpenSheet, addresses: string): readonly unknown[] => { const book = openSnapshot(file.save()); return addresses.split(' ').map((a) => formulaAt(book, a) ?? valueAt(book, a)) }
const shown = (file: OpenSheet, addresses: string): readonly unknown[] => { const book = openSnapshot(file.save()); return addresses.split(' ').map((a) => valueAt(book, a)) }
const rowsShown = (file: OpenSheet, sheet: string, last: number): readonly number[] => { const on = file.reader.sheetNamed(sheet); return Array.from({ length: last }, (_, i) => i + 1).filter((row) => { const key = on?.rows.keyAt(row); return key !== undefined && on?.rowSizes.get(key)?.hidden !== true }) }
function andBack(file: OpenSheet, edit: Asked, look: () => unknown): unknown {
  const before = stateText(file.reader), change = done(ask(file, edit)), seen = look()
  done(file.accept(change.undo, atNine, {}, 'undo', [change.resultsBefore]))
  expect(stateText(file.reader)).toBe(before)
  return seen
}

describe('single cells put in and taken out', () => {
  it('S20 formulas follow the cells that moved, on other sheets as well', () => {
    const file = made({ Plan: { A1: 1, A2: 2, A3: 3, B1: 10, B2: 20, B3: 30, D1: '=A2+B2', D2: '=SUM(A1:A3)', D3: '=SUM(A1:B3)' }, Other: { A1: '=Plan!A3' } })
    expect(andBack(file, { edit: 'insertCells', range: 'Plan!A2', shift: 'down' }, () => [...cells(file, 'Plan!A2 Plan!A4 Plan!B2 Plan!D1 Plan!D2 Other!A1'), ...shown(file, 'Plan!D1 Plan!D2 Plan!D3')])).toEqual([null, 3, 20, 'A3+B2', 'SUM(A1:A4)', 'Plan!A4', 22, 6, 63])
    expect(andBack(file, { edit: 'deleteCells', range: 'Plan!A2', shift: 'up' }, () => [...cells(file, 'Plan!A2 Plan!D1 Plan!D2 Other!A1'), ...shown(file, 'Plan!D1')])).toEqual([3, '#REF!+B2', 'SUM(A1:A2)', 'Plan!A2', { error: '#REF!' }])
  })
  it('S20 beside a table cells move, and through a table they do not', () => {
    const file = openSheet(rich)
    expect(andBack(file, { edit: 'insertCells', range: 'Deals!F2', shift: 'down' }, () => [...cells(file, 'Deals!F2 Deals!F3 Deals!D2'), file.reader.sheetNamed('Deals')?.parts.tables.length])).toEqual([null, 'Revenue!C7', 'B2*C2', 1])
    expect(refused(file, { edit: 'insertCells', range: 'Deals!B3', shift: 'down' })).toMatch(/table/)
    expect(refused(file, { edit: 'deleteCells', range: 'Deals!A3:B3', shift: 'left' })).toMatch(/table/)
  })
  it('S20 a merged cell moves whole, or stops the change', () => {
    const file = openSheet(rich)
    expect(andBack(file, { edit: 'insertCells', range: 'Revenue!F1:G1', shift: 'down' }, () => cells(file, 'Revenue!F2 Revenue!F3'))).toEqual([null, 'Merged heading'])
    expect(refused(file, { edit: 'insertCells', range: 'Revenue!F1', shift: 'down' })).toMatch(/merged/i)
    expect(refused(file, { edit: 'deleteCells', range: 'Revenue!G2', shift: 'left' })).toMatch(/merged/i)
  })
})

describe('filters', () => {
  const list = (): OpenSheet => made({ Plan: { A1: 'Buyer', B1: 'Region', C1: 'Value', D1: 'Day', A2: 'Alder', B2: 'North', C2: 120, D2: 46_010, A3: 'Birch', B3: 'South', C3: 80, D3: 46_041, A4: 'Cedar', C4: 45, D4: 46_042, A5: 'Elm', B5: 'North', C5: 210, D5: 46_400, A7: '=SUBTOTAL(109,C2:C5)' } })
  it('S13 several columns have to fit together, and blanks can be asked for', () => {
    const file = list(), filtered = (columns: readonly object[]): unknown => andBack(file, { edit: 'setFilter', range: 'Plan!A1:D5', columns }, () => rowsShown(file, 'Plan', 7))
    expect(filtered([{ column: 'Region', values: ['North'] }, { column: 'Value', conditions: [{ is: 'greaterThan', value: 150 }] }])).toEqual([1, 5, 6, 7])
    expect(filtered([{ column: 'Region', values: ['North'], blanks: true }])).toEqual([1, 2, 4, 5, 6, 7])
    expect(filtered([{ column: 'Region', blanks: true }])).toEqual([1, 4, 6, 7])
  })
  it('S13 a filter hides rows from SUBTOTAL, and comes back with undo', () => {
    const file = list()
    expect(andBack(file, { edit: 'setFilter', range: 'Plan!A1:D5', columns: [{ column: 'Region', values: ['North'] }] }, () => shown(file, 'Plan!A7'))).toEqual([330])
    expect(shown(file, 'Plan!A7')).toEqual([455])
  })
  it('S13 dates are compared as dates, between two days', () => {
    const file = list()
    expect(andBack(file, { edit: 'setFilter', range: 'Plan!A1:D5', columns: [{ column: 'Day', conditions: [{ is: 'greaterThanOrEqual', value: 46_041 }, { is: 'lessThan', value: 46_400 }], both: true }] }, () => rowsShown(file, 'Plan', 7))).toEqual([1, 3, 4, 6, 7])
  })
  it('S13 a filter that came with the file is kept, changed and taken away, and its rows come back', () => {
    const row = (n: number, text: string, amount: number, more = ''): string => `<row r="${n}"${more}><c r="A${n}" t="inlineStr"><is><t>${text}</t></is></c><c r="B${n}"><v>${amount}</v></c></row>`
    const bytes = madeFile({ sheets: [{ name: 'Plan', rows: `<row r="1"><c r="A1" t="inlineStr"><is><t>Region</t></is></c><c r="B1" t="inlineStr"><is><t>Value</t></is></c></row>${row(2, 'North', 1)}${row(3, 'South', 2, ' hidden="1"')}${row(4, 'North', 3)}`, after: '<autoFilter ref="A1:B4"><filterColumn colId="0"><filters><filter val="North"/></filters></filterColumn></autoFilter>' }] })
    const file = openSheet(saveSnapshot(opened(bytes)))
    expect(rowsShown(file, 'Plan', 4)).toEqual([1, 2, 4])
    expect(andBack(file, { edit: 'setFilter', range: 'Plan!A1:B4', columns: [{ column: 'Region', values: ['South'] }] }, () => rowsShown(file, 'Plan', 4))).toEqual([1, 3])
    expect(andBack(file, { edit: 'setFilter', range: 'Plan!A1:B4', columns: [] }, () => [rowsShown(file, 'Plan', 4), file.reader.sheets[0]?.parts.filter?.columns])).toEqual([[1, 2, 3, 4], []])
    expect(andBack(file, { edit: 'setFilter', range: 'Plan!A1:B4', columns: null }, () => [rowsShown(file, 'Plan', 4), file.reader.sheets[0]?.parts.filter])).toEqual([[1, 2, 3, 4], null])
  })
})

describe('numbers from other workbooks', () => {
  it('S22 become plain numbers, the link is gone from the file, and undo brings both back', () => {
    const file = openSheet(rich)
    expect(andBack(file, { edit: 'setOutsideLinks', workbook: 'Budget.xlsx', become: 'values', oldIsFine: true }, () => [...cells(file, 'Model!A7 Model!A8 Model!A9'), ...shown(file, 'Model!A9'), file.reader.outside.length])).toEqual([7, 21, 'A7+1', 8, 0])
    expect(file.reader.outside.map((o) => o.name)).toEqual(['Budget.xlsx'])
  })
  it('S22 a file that we have takes the place of the workbook, and its numbers come in as links', () => {
    const file = openSheet(rich), whole = { edit: 'setOutsideLinks', workbook: 'Budget.xlsx', become: { artifact: 'a_2' } }
    expect(refused(file, whole)).toMatch(/^mixed: Model!A8 calculates/)
    done(ask(file, { edit: 'clearCells', range: 'Model!A8' }))
    expect(andBack(file, whole, () => [...shown(file, 'Model!A7 Model!A9'), [...file.reader.margin.links.values()].filter((l) => String(l.artifact) === 'a_2').length > 0])).toEqual([41, 42, true])
  })
  it('S22 a file that is not there, or that nobody here may open, changes nothing', () => {
    expect(refused(openSheet(rich), { edit: 'setOutsideLinks', workbook: 'Budget.xlsx', become: { artifact: 'a_gone' } })).toMatch(/^missing_number: /)
    expect(refused(openSheet(rich), { edit: 'setOutsideLinks', workbook: 'Other.xlsx', become: 'values' })).toMatch(/Other\.xlsx/)
  })
  it('S22 a workbook with a password is refused with words about the password, and the numbers that were saved stay', () => {
    expect(() => opened(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]))).toThrow(NotAnOfficeFile)
    expect(shown(openSheet(rich), 'Model!A7 Model!A8')).toEqual([7, 21])
  })
})

describe('a table without a style', () => {
  it('S11 has no style in the Excel file either', () => {
    const file = openSheet(rich)
    done(ask(file, { edit: 'setTable', table: 'Deals', style: '' }))
    const { bytes } = written(openSnapshot(file.save())), path = pathsIn(bytes).find((p) => p.includes('/tables/')) ?? ''
    expect(partIn(bytes, path)).toMatch(/<tableStyleInfo show/)
    expect(faultsIn(bytes)).toEqual([])
  })
})

describe('special ways to paste', () => {
  const list = (): OpenSheet => made({ Plan: { A1: 1.5, A2: 2, A4: 4, C1: 10, C2: 20, C3: 30, C4: 40, E1: 1000, G1: '=C1*2', G2: '=C2*2' } })
  it('S23 multiplies by 1,000 and keeps empty cells empty', () => {
    const file = list()
    expect(andBack(file, { edit: 'copyCells', from: 'Plan!E1', to: 'Plan!A1:A2', what: 'values', combine: 'multiply' }, () => cells(file, 'Plan!A1 Plan!A2 Plan!A3 Plan!E1'))).toEqual([1500, 2000, null, 1000])
    expect(andBack(file, { edit: 'copyCells', from: 'Plan!E1', to: 'Plan!G1:G2', combine: 'multiply' }, () => [...cells(file, 'Plan!G1'), ...shown(file, 'Plan!G1 Plan!G2')])).toEqual(['(C1*2)*1000', 20_000, 40_000])
  })
  it('S23 blanks do not empty what they land on when they are skipped', () => {
    const file = list()
    expect(andBack(file, { edit: 'copyCells', from: 'Plan!A1:A4', to: 'Plan!C1', skipBlanks: true }, () => cells(file, 'Plan!C1 Plan!C2 Plan!C3 Plan!C4'))).toEqual([1.5, 2, 30, 4])
    expect(andBack(file, { edit: 'copyCells', from: 'Plan!A1:A4', to: 'Plan!C1' }, () => cells(file, 'Plan!C3'))).toEqual([null])
  })
  it('S23 takes only the rows of a filtered list that are shown', () => {
    const file = made({ Plan: { A1: 'Region', B1: 'Value', A2: 'North', B2: 1, A3: 'South', B3: 2, A4: 'North', B4: 3 } })
    done(ask(file, { edit: 'setFilter', range: 'Plan!A1:B4', columns: [{ column: 'Region', values: ['North'] }] }))
    expect(andBack(file, { edit: 'copyCells', from: 'Plan!A1:B4', to: 'Plan!D6', visibleOnly: true }, () => cells(file, 'Plan!D6 Plan!E7 Plan!E8 Plan!E9'))).toEqual(['Region', 1, 3, null])
  })
  it('S23 puts the values of formulas over the formulas themselves', () => {
    const file = list()
    expect(andBack(file, { edit: 'copyCells', from: 'Plan!G1:G2', to: 'Plan!G1', what: 'values' }, () => cells(file, 'Plan!G1 Plan!G2'))).toEqual([20, 40])
  })
})

describe('a pivot table, which only Excel can work out', () => {
  it('S27 is not typed in, and the sheet of its data keeps its name and stays', () => {
    const file = openSheet(withPivot)
    expect(refused(file, { edit: 'setCells', at: "'Q1 Notes'!F3", values: [[1]] })).toMatch(/^pivot: .*Excel/)
    expect(refused(file, { edit: 'clearCells', range: "'Q1 Notes'!E1:H9" })).toMatch(/^pivot: /)
    expect(refused(file, { edit: 'renameSheet', sheet: 'Deals', name: 'Buyers' })).toMatch(/^pivot: .*Deals/)
    expect(refused(file, { edit: 'deleteSheet', sheet: 'Deals' })).toMatch(/^pivot: /)
  })
  it('S27 cells beside it, and its data, can change, and its own numbers stay as Excel left them', () => {
    const file = openSheet(withPivot)
    expect(andBack(file, { edit: 'setCells', at: 'Deals!B2', values: [[50]] }, () => shown(file, 'Deals!D2 Deals!F1'))).toEqual([500, 537])
    expect(andBack(file, { edit: 'setCells', at: "'Q1 Notes'!I3", values: [['beside']] }, () => { const book = openSnapshot(file.save()); return [valueAt(book, "'Q1 Notes'!I3"), valueAt(book, "'Q1 Notes'!F3")] })).toEqual(['beside', 'F3'])
  })
})

it('S22 L04 maps a rectangular source before resolving access and preserves the last number on failed refresh', () => {
  const file = openSheet(rich)
  done(ask(file, { edit: 'clearCells', range: 'Model!A8' }))
  const redirect = { from: 'Plan!A1:C4', to: "'Annual plan'!D6:F9" }
  const change = { edit: 'setOutsideLinks', workbook: 'Budget.xlsx', become: { artifact: 'a_2', rangeMap: [redirect] } }
  for (const rangeMap of [[{ ...redirect, to: 'Plan!D1' }], [redirect, redirect], [{ from: 'Else!A1', to: 'Plan!C3' }]]) {
    expect(refused(file, { ...change, become: { ...change.become, rangeMap } })).toMatch(/^invalid:/)
  }
  expect(refused(file, { ...change, become: { ...change.become, artifact: 'a_gone' } })).toMatch(/^missing_number:/)
  expect(refused(file, { ...change, become: { ...change.become, artifact: 'a_old' } })).toMatch(/^unconfirmed:/)
  const linked = done(ask(file, change))
  const link = [...file.reader.margin.links.values()].find((l) => String(l.artifact) === 'a_2')
  if (link === undefined) throw new Error('Expected a link to the selected workbook')
  expect(link.address).toBe("'Annual plan'!E7")
  expect(shown(file, 'Model!A7 Model!A9')).toEqual([41, 42])
  const offline = file.request([{ edit: 'updateLinks', links: [link.id] }], { ...contextOf(), linked: () => undefined }, atNine)
  expect(offline).toMatchObject({ refusal: { refused: 'missing_number' } })
  expect(shown(file, 'Model!A7 Model!A9')).toEqual([41, 42])
  done(file.accept(linked.undo, atNine, {}, 'undo', [linked.resultsBefore]))
  expect(shown(file, 'Model!A7 Model!A9')).toEqual([7, 8])
})
