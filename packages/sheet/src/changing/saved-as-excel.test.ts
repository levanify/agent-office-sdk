import { describe, expect, it } from 'vitest'
import { bytesOfText, OfficePackage } from '@office/ooxml'
import { faultsIn, formulaAt, madeFile, opened, partIn, reopened, valueAt, written } from '../file/made-file.ts'
import { openSnapshot, saveSnapshot } from '../file/snapshot.ts'
import { formulasLeftAt, heldAsValues, withValuesAt } from '../returned/lost-link-cells.ts'
import { everyEdit } from './every-edit.data.ts'
import { atNine, calculated, contextOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { seenText } from './seen-text.ts'

const rich = calculated(),
  asExcel = saveSnapshot(reopened(openSnapshot(rich))),
  withoutTheirWorkbook = ['Model!A7', 'Model!A8']
const ask = (
  file: OpenSheet,
  edit: string,
  input: Readonly<Record<string, unknown>>,
): ReturnType<OpenSheet['request']> => file.request([{ edit, ...input }], contextOf(), atNine)
const refusedFor = (file: OpenSheet, edit: string, input: Readonly<Record<string, unknown>>): string => {
  const tried = ask(file, edit, input)
  return 'refusal' in tried ? `${tried.refusal.refused}: ${tried.refusal.message}` : 'done'
}

describe('a spreadsheet that was edited and saved as an Excel file', () => {
  for (const { edit, proves, inputs } of everyEdit)
    it(`${proves} F02 shows the same after ${edit} when the Excel file is opened again`, () => {
      for (const input of inputs)
        for (const from of [rich, asExcel]) {
          const file = openSheet(from),
            tried = ask(file, edit, input)
          if ('refusal' in tried) {
            expect(from).toBe(asExcel)
            continue
          }
          const { bytes, notes = [] } = written(file.reader),
            before = openSnapshot(from),
            after = openSnapshot(file.save()),
            held = heldAsValues(before, before, after)
          expect(held).toHaveLength(formulasLeftAt(before, withoutTheirWorkbook, after))
          for (const { place } of held) expect(notes.join(' ')).toContain(place)
          expect(faultsIn(bytes)).toEqual([])
          expect(seenText(opened(bytes))).toBe(seenText(withValuesAt(after, held)))
        }
    })
})

describe('what an Excel file cannot keep', () => {
  const macroSheet = (): OpenSheet => {
    const made = madeFile({
        sheets: [{ rows: '<row r="1"><c r="A1"><v>1</v></c></row>' }],
        workbook: { relations: '' },
      }),
      parts = OfficePackage.open(made)
    parts.setBytes(
      'xl/macrosheets/sheet1.xml',
      bytesOfText(
        '<xm:macrosheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><sheetData/></xm:macrosheet>',
      ),
      'application/vnd.ms-excel.macrosheet+xml',
    )
    const id = parts.relate(
      'xl/workbook.xml',
      'http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet',
      'xl/macrosheets/sheet1.xml',
    )
    parts.setBytes(
      'xl/workbook.xml',
      bytesOfText(
        partIn(made, 'xl/workbook.xml').replace(
          '</sheets>',
          `<sheet name="Macro1" sheetId="9" r:id="${id}"/></sheets>`,
        ),
      ),
    )
    return openSheet(saveSnapshot(opened(parts.save(1))))
  }
  const onMacros: readonly (readonly [string, Readonly<Record<string, unknown>>])[] = [
    ['setCells', { at: 'Macro1!A1', values: [[1]] }],
    ['fillCells', { range: 'Macro1!A1:A3', direction: 'down' }],
    ['copyCells', { from: 'Sheet1!A1', to: 'Macro1!A1' }],
    ['copyCells', { from: 'Macro1!A1', to: 'Sheet1!A1' }],
    ['moveCells', { from: 'Sheet1!A1', to: 'Macro1!A1' }],
    ['clearCells', { range: 'Macro1!A1' }],
    ['insertCells', { range: 'Macro1!A1', shift: 'down' }],
    ['deleteCells', { range: 'Macro1!A1', shift: 'up' }],
    ['mergeCells', { range: 'Macro1!A1:B1', how: 'merge' }],
    ['setNote', { cell: 'Macro1!A1', text: 'x' }],
    ['insertRows', { before: 'Macro1!1', count: 1 }],
    ['deleteRows', { rows: 'Macro1!1:1' }],
    ['insertColumns', { before: 'Macro1!A', count: 1 }],
    ['deleteColumns', { columns: 'Macro1!A:A' }],
    ['setSize', { rows: 'Macro1!1:1', size: 30 }],
    ['setHidden', { columns: 'Macro1!A:A', hidden: true }],
    ['setStyle', { range: 'Macro1!A1', font: { bold: true } }],
    ['setTable', { range: 'Macro1!A1:B3', name: 'T' }],
    ['sort', { range: 'Macro1!A1:B3', by: [{ column: 'A', descending: false }] }],
    ['setFilter', { range: 'Macro1!A1:B3', columns: [] }],
    ['setConditionalFormats', { range: 'Macro1!A1', rules: [] }],
    ['setInputRule', { range: 'Macro1!A1', rule: { allow: 'list', from: ['a'] } }],
    ['linkTo', { at: 'Macro1!A1', artifact: 'a_1', address: 'Model!C12' }],
    ['addComment', { at: 'Macro1!A1', text: 'x' }],
    ['setPageSetup', { sheet: 'Macro1', direction: 'landscape' }],
    ['setSheetView', { sheet: 'Macro1', zoom: 80 }],
    ['protectSheet', { sheet: 'Macro1', on: true }],
    ['copySheet', { sheet: 'Macro1' }],
  ]
  for (const [edit, input] of onMacros)
    it(`F05 ${edit} is refused on a sheet of macros, and says to use another sheet`, () => {
      const file = macroSheet(),
        before = file.save()
      expect(refusedFor(file, edit, input)).toMatch(
        /^(not_allowed|in_the_way): Macro1 is a sheet of charts, macros or dialogs.*Use another sheet/u,
      )
      expect(file.save()).toEqual(before)
    })
  it('F05 a sheet of macros can still be hidden, and is not renamed or moved, because macros may name it', () => {
    const file = macroSheet()
    done(ask(file, 'setSheetView', { sheet: 'Macro1', hidden: true }))
    const { bytes } = written(file.reader)
    expect(opened(bytes).sheets.map((s) => [s.name, s.visibility])).toEqual([
      ['Sheet1', 'visible'],
      ['Macro1', 'hidden'],
    ])
    expect(faultsIn(bytes)).toEqual([])
    for (const [edit, input] of [
      ['renameSheet', { name: 'Old' }],
      ['moveSheet', { position: 1 }],
    ] as const)
      expect(refusedFor(file, edit, { sheet: 'Macro1', ...input })).toMatch(/^unsupported: .*Do this edit in Excel/u)
  })
  it('S01 the longest text is kept whole, and a longer one is refused', () => {
    const file = openSheet(rich),
      most = 'x'.repeat(32_767)
    done(ask(file, 'setCells', { at: 'Revenue!J1', values: [[most], [{ kind: 'text', text: `=${most.slice(1)}` }]] }))
    expect([valueAt(reopened(file.reader), 'Revenue!J1'), valueAt(reopened(file.reader), 'Revenue!J2')]).toEqual([
      most,
      `=${most.slice(1)}`,
    ])
    for (const value of [`${most}x`, { kind: 'text', text: `${most}x` }])
      expect(refusedFor(file, 'setCells', { at: 'Revenue!J3', values: [[value]] })).toMatch(/32767 characters.* 32768/u)
  })
  it('S01 the longest formula is kept whole, and a longer one is refused, also when a copy would make it longer', () => {
    const file = openSheet(rich),
      longest = `=1${'+A1'.repeat(2_730)}+`.replace(/\+$/, '')
    done(ask(file, 'setCells', { at: 'Deals!J1', values: [[longest]] }))
    expect(formulaAt(reopened(file.reader), 'Deals!J1')).toBe(longest.slice(1))
    expect(refusedFor(file, 'setCells', { at: 'Deals!J2', values: [[`${longest}+1`]] })).toMatch(/8192 characters/u)
    expect(refusedFor(file, 'copyCells', { from: 'Deals!J1', to: 'Deals!J200' })).toMatch(
      /^not_allowed: Excel allows 8192 characters.*Split it/u,
    )
    expect(refusedFor(file, 'fillCells', { range: 'Deals!J1:AZ1', direction: 'right' })).toMatch(
      /^not_allowed: Excel allows 8192 characters/u,
    )
  })
  it('S09 a sheet gets no name that makes a formula longer than Excel allows', () => {
    const file = openSheet(rich),
      name = 'A much longer name for revenue'
    done(
      ask(file, 'setCells', {
        at: 'Deals!J1',
        values: [[`=${Array.from({ length: 600 }, () => 'Revenue!B3').join('+')}`]],
      }),
    )
    expect(refusedFor(file, 'renameSheet', { sheet: 'Revenue', name })).toMatch(
      /^bad_name: .*Deals!J1 would have \d+ characters.*shorter name/u,
    )
    done(ask(file, 'renameSheet', { sheet: 'Revenue', name: 'Sales' }))
    expect(valueAt(reopened(file.reader), 'Deals!J1')).toBe(60_000)
  })
})
