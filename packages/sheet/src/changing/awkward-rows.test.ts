import { describe, expect, it } from 'vitest'
import { writtenWorkbook, type WrittenBook } from '../calculator/written-workbook.ts'
import { loadFormula, writeFormula } from '../calculator/formula-text.ts'
import { faultsIn, formulaAt, valueAt, written } from '../file/made-file.ts'
import { openSnapshot } from '../file/snapshot.ts'
import { boxIn } from '../model/boxes.ts'
import { writeBox } from '../model/address.ts'
import type { Area, StoredFormula } from '../model/cell.ts'
import { atNine, calculated, contextOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { stateText } from './state-text.ts'

const lost = { error: '#REF!' }
type Asked = Readonly<Record<string, unknown>> & { readonly edit: string }
const rich = calculated(), made = (sheets: WrittenBook['sheets']): OpenSheet => openSheet(calculated(writtenWorkbook({ sheets })))
const ask = (file: OpenSheet, ...edits: readonly Asked[]): ReturnType<OpenSheet['request']> => file.request(edits, contextOf(), atNine)
const refused = (file: OpenSheet, edit: Asked): string => { const before = stateText(file.reader), tried = ask(file, edit); expect(stateText(file.reader)).toBe(before); return 'refusal' in tried ? `${tried.refusal.refused}: ${tried.refusal.message}` : 'it was done' }
const cells = (file: OpenSheet, addresses: string): readonly unknown[] => { const book = openSnapshot(file.save()); return addresses.split(' ').map((a) => formulaAt(book, a) ?? valueAt(book, a)) }
const shown = (file: OpenSheet, addresses: string): readonly unknown[] => { const book = openSnapshot(file.save()); return addresses.split(' ').map((a) => valueAt(book, a)) }
const areas = (file: OpenSheet, sheet: string, of: readonly Area[]): readonly string[] => { const on = file.reader.sheetNamed(sheet); return of.map((area) => { const box = on === undefined ? undefined : boxIn(on, area); return box === undefined ? 'gone' : writeBox(box) }) }
const spoken = (file: OpenSheet, sheet: string, stored: StoredFormula | undefined): string => { const on = file.reader.sheetNamed(sheet); return stored === undefined || on === undefined ? '' : writeFormula(loadFormula(stored), { book: file.reader, sheet: on, row: 1, column: 1 }) }
const choicesIn = (file: OpenSheet): string => spoken(file, 'Deals', file.reader.sheetNamed('Deals')?.parts.inputRules[0]?.first), namesIn = (file: OpenSheet): string => spoken(file, 'Revenue', file.reader.names.find((n) => n.name === 'AllRevenue')?.means)
const merges = (file: OpenSheet): readonly string[] => areas(file, 'Revenue', file.reader.sheetNamed('Revenue')?.parts.merges ?? [])
const table = (file: OpenSheet): readonly string[] => areas(file, 'Deals', (file.reader.sheetNamed('Deals')?.parts.tables ?? []).map((t) => t.area))
function andBack(file: OpenSheet, edit: Asked, look: () => unknown): unknown {
  const before = stateText(file.reader), change = done(ask(file, edit)), seen = look()
  done(file.accept(change.undo, atNine, {}, 'undo', [change.resultsBefore]))
  expect(stateText(file.reader)).toBe(before)
  return seen
}

describe('rows and columns put in at awkward places', () => {
  const plan = (): OpenSheet => made({ Plan: { A1: 1, A2: 2, A3: 3, A4: '=SUM(A1:A3)', B4: '=A4*2', C1: '=Plan!A1' }, Other: { A1: '=Plan!A2', A2: '=SUM(Plan!A:A)' } })
  it('S02 at the top of the sheet everything moves down, on other sheets as well', () => {
    const file = plan()
    expect(andBack(file, { edit: 'insertRows', before: 'Plan!1', count: 2 }, () => cells(file, 'Plan!A1 Plan!A3 Plan!A6 Plan!B6 Plan!C3 Other!A1'))).toEqual([null, 1, 'SUM(A3:A5)', 'A6*2', 'Plan!A3', 'Plan!A4'])
    expect(andBack(file, { edit: 'insertColumns', before: 'Plan!A', count: 1 }, () => cells(file, 'Plan!A1 Plan!B4 Plan!C4 Other!A1 Other!A2'))).toEqual([null, 'SUM(B1:B3)', 'B4*2', 'Plan!B2', 'SUM(Plan!B:B)'])
  })
  it('S02 inside a range the range grows, and after its last row it does not', () => {
    const file = plan()
    expect(andBack(file, { edit: 'insertRows', before: 'Plan!2', values: [[10]] }, () => [...cells(file, 'Plan!A5'), ...shown(file, 'Plan!A5 Plan!B5')])).toEqual(['SUM(A1:A4)', 16, 32])
    expect(andBack(file, { edit: 'insertRows', before: 'Plan!6', count: 1 }, () => cells(file, 'Plan!A4'))).toEqual(['SUM(A1:A3)'])
  })
  it('S02 below everything, and at the last row of the sheet, only the count of rows is the limit', () => {
    const file = plan()
    expect(andBack(file, { edit: 'insertRows', before: 'Plan!1048575', count: 1 }, () => cells(file, 'Plan!A4'))).toEqual(['SUM(A1:A3)'])
    done(ask(file, { edit: 'setCells', at: 'Plan!D1048576', values: [['last']] }))
    expect(refused(file, { edit: 'insertRows', before: 'Plan!2', count: 1 })).toMatch(/^falls_off: .*1048576 rows/)
    done(ask(file, { edit: 'setCells', at: 'Plan!XFD1', values: [['far right']] }))
    expect(refused(file, { edit: 'insertColumns', before: 'Plan!B', count: 1 })).toMatch(/^falls_off: .*16384 columns/)
  })
  it('S02 inside a merged cell the merged cell grows, and before it moves', () => {
    const file = openSheet(rich)
    expect(andBack(file, { edit: 'insertRows', before: 'Revenue!13', count: 2 }, () => merges(file))).toEqual(['F2:G2', 'F12:G15'])
    expect(andBack(file, { edit: 'insertColumns', before: 'Revenue!G', count: 1 }, () => merges(file))).toEqual(['F2:H2', 'F12:H13'])
    expect(andBack(file, { edit: 'insertRows', before: 'Revenue!12', count: 1 }, () => merges(file))).toEqual(['F2:G2', 'F13:G14'])
  })
  it('S02 inside a table the table grows, and its column of formulas goes on', () => {
    const file = openSheet(rich)
    expect(andBack(file, { edit: 'insertRows', before: 'Deals!3', values: [['New', 4, 5]] }, () => [...table(file), ...cells(file, 'Deals!A3 Deals!D3 Deals!D4'), ...shown(file, 'Deals!D3 Deals!F1')])).toEqual(['A1:D5', 'New', 'B3*C3', 'B4*C4', 20, 107])
    expect(andBack(file, { edit: 'insertColumns', before: 'Deals!B', count: 1 }, () => [...table(file), ...(file.reader.sheetNamed('Deals')?.parts.tables[0]?.columns.map((c) => c.name) ?? [])])).toEqual(['A1:E4', 'Company', 'Column1', 'Price', 'Units', 'Value'])
  })
})

describe('rows and columns taken out at awkward places', () => {
  const plan = (): OpenSheet => made({ Plan: { A1: 'Net', A2: 2, A3: 3, A4: 4, A5: '=SUM(A2:A4)' }, Other: { A1: '=SUM(Plan!A2:A4)', A2: '=Plan!A3', A3: '=A2+1' } })
  it('S03 a whole range leaves an error, and one end makes the range shorter', () => {
    const file = plan()
    expect(andBack(file, { edit: 'deleteRows', rows: 'Plan!2:4' }, () => [...cells(file, 'Plan!A2 Other!A1 Other!A2'), ...shown(file, 'Plan!A2 Other!A3')])).toEqual(['SUM(#REF!)', 'SUM(#REF!)', '#REF!', lost, lost])
    expect(andBack(file, { edit: 'deleteRows', rows: 'Plan!4:4' }, () => [...cells(file, 'Plan!A4 Other!A1'), ...shown(file, 'Plan!A4')])).toEqual(['SUM(A2:A3)', 'SUM(Plan!A2:A3)', 5])
    expect(andBack(file, { edit: 'deleteRows', rows: 'Plan!2:2' }, () => cells(file, 'Plan!A4 Other!A1 Other!A2'))).toEqual(['SUM(A2:A3)', 'SUM(Plan!A2:A3)', 'Plan!A2'])
  })
  it('S03 a heading of a table stays, and other rows of it go', () => {
    const file = openSheet(rich)
    expect(refused(file, { edit: 'deleteRows', rows: 'Deals!1:1' })).toMatch(/heading/)
    expect(andBack(file, { edit: 'deleteRows', rows: 'Deals!2:3' }, () => [...table(file), ...shown(file, 'Deals!F1')])).toEqual(['A1:D2', 16])
  })
  it('S03 part of an array formula stays whole', () => {
    expect(refused(openSheet(rich), { edit: 'deleteRows', rows: 'Revenue!4:4' })).toMatch(/H3:H4/)
  })
  it('S03 a name, a rule, a chart and a dropdown that used the rows', () => {
    const file = openSheet(rich)
    done(ask(file, { edit: 'setInputRule', range: 'Deals!H2', rule: { allow: 'list', from: 'Revenue!A8:A9' } }, { edit: 'addChart', on: 'Revenue!K2', kind: 'column', data: { range: 'Revenue!A8:C9', seriesIn: 'rows' } }))
    const look = (): unknown => { const { reader } = file, on = reader.sheetNamed('Revenue'); return { rules: areas(file, 'Revenue', on?.parts.formatRules.flatMap((r) => r.areas) ?? []), drawings: on?.parts.drawings.length, choices: choicesIn(file), faults: faultsIn(written(openSnapshot(file.save())).bytes) } }
    const before = { rules: ['B3:C9'], drawings: 3, choices: 'Revenue!$A$8:$A$9', faults: [] }
    expect(look()).toEqual(before)
    expect(andBack(file, { edit: 'deleteRows', rows: 'Revenue!8:9' }, () => [look(), ...shown(file, 'Revenue!B9')])).toEqual([{ ...before, rules: ['B3:C7'], choices: '#REF!' }, 0])
    expect(look()).toEqual(before)
    expect(andBack(file, { edit: 'deleteRows', rows: 'Revenue!3:6' }, () => [namesIn(file), ...shown(file, 'Deals!F3')])).toEqual(['#REF!', lost])
  })
})
