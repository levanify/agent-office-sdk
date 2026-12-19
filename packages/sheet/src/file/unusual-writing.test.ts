import { isRefusal } from '@office/core'
import { BrokenXml, OfficePackage } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { atNine, calculated, contextOf, done, openSheet, type OpenSheet } from '../changing/on-the-rich-workbook.ts'
import { faultsIn, madeFile, opened, partIn, related, reopened, typed, valueAt, written, type FileText } from './made-file.ts'
import { leaveAsOffice } from './office-file.ts'
import { formulaText } from './read-formulas.ts'
import { openSnapshot } from './snapshot.ts'

const asked = (file: OpenSheet, edit: Readonly<Record<string, unknown>> & { readonly edit: string }): void => { done(file.request([edit], contextOf(), atNine)) }
const loaded = (text: FileText): OpenSheet => openSheet(calculated(opened(madeFile(text)))), one = (rows: string, more: object = {}): OpenSheet => loaded({ sheets: [{ name: 'S', rows, ...more }] })
const shown = (file: OpenSheet, ...addresses: readonly string[]): readonly unknown[] => { const book = openSnapshot(file.save()); return addresses.map((a) => valueAt(book, a)) }
const sheetXml = (file: OpenSheet): string => partIn(written(file.reader).bytes, 'xl/worksheets/sheet1.xml')
const spillMarks = '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" cellMeta="1"/></metadataTypes><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>'

describe('files that other programs write in their own way', () => {
  it.each([['in row 0', '<row r="0"><c r="A0"><v>41</v></c></row>'], ['below the last row', '<row r="1048577"><c r="A1048577"><v>41</v></c></row>'], ['behind the last column', '<row r="9"><c r="XFE9"><f>1+1</f></c></row>'], ['twice', '<row r="9"><c r="A9"><v>41</v></c><c r="A9"><v>42</v></c></row>']])('F04 refuses a file with a cell %s, because its content would be lost', (_, rows) => { expect(() => opened(madeFile({ sheets: [{ rows }] }))).toThrow(BrokenXml) })
  it('F04 opens a file with an empty cell at a place that a sheet does not have', () => { expect(valueAt(opened(madeFile({ sheets: [{ rows: '<row r="0"><c r="A0"/></row><row r="1"><c r="A1"><v>7</v></c></row>' }] })), 'A1')).toBe(7) })
  it.each([
    ['sheetData', { sheets: [{ after: '<sheetData><row r="9"><c r="A9"><v>9</v></c></row></sheetData>' }] }], ['hyperlinks', { sheets: [{ after: '<hyperlinks/><hyperlinks/>' }] }],
    ['sheets', { sheets: [{}], workbook: { after: '<sheets/>' } }], ['definedNames', { sheets: [{}], workbook: { after: '<definedNames/><definedNames/>' } }],
  ] satisfies readonly (readonly [string, FileText])[])('F04 refuses a file with two lists of one kind (%s), because only one of them would come back', (_, text) => { expect(() => opened(madeFile(text))).toThrow(BrokenXml) })
  for (const [says, rows] of [['single quotes', "<row r='1'><c r='B1'><v>42</v></c></row>"], ['spaces around the equals signs', '<row r = "1"><c r ="B1"><v>42</v></c></row>'], ['both quotes in one tag', `<row r="1"><c s="0" r='B1'><v>42</v></c></row>`]] as const) it(`S04 a cell that moved has one address: ${says}`, () => {
    const file = one(rows)
    asked(file, { edit: 'insertRows', before: 'S!1', count: 1 })
    expect(sheetXml(file)).toMatch(/<row r="2"><c(?: s="0")? r="B2"><v>42<\/v>/)
    expect(sheetXml(file)).not.toContain('B1')
    expect(faultsIn(written(file.reader).bytes)).toEqual([])
    expect(valueAt(reopened(file.reader), 'S!B2')).toBe(42)
  })
  it('S08 rows keep their height, and hidden rows stay hidden, with either kind of quotes', () => {
    const file = one(`<row r="1" hidden='1'><c r="A1"><v>42</v></c><c r="B1"><f>SUBTOTAL(109,A1)</f><v>0</v></c></row><row r="2" ht='30' customHeight='1'><c r="A2"><v>1</v></c></row>`)
    expect([...file.reader.sheets[0]?.rowSizes.values() ?? []]).toMatchObject([{ hidden: true }, { size: 30, hidden: false }])
    asked(file, { edit: 'setCells', at: 'S!C1', values: [[1]] })
    expect(shown(file, 'S!B1')).toEqual([0])
  })
  it('S15 array formulas, shared formulas and links are read with either kind of quotes', () => {
    const file = one(`<row r='1'><c r='A1'><v>1</v></c><c r='B1'><f t='array' ref='B1:B2'>A1:A2*10</f><v>10</v></c><c r='C1'><f t='shared' ref='C1:C2' si='0'>A1+1</f><v>2</v></c></row><row r='2'><c r='A2'><v>2</v></c><c r='B2'><v>20</v></c><c r='C2'><f t='shared' si='0'/><v>3</v></c></row>`, {
      after: `<hyperlinks><hyperlink ref='A1' r:id='rId9'/></hyperlinks>`, relations: related('rId9', 'hyperlink', 'https://example.com/').replace('/>', ' TargetMode="External"/>'),
    })
    asked(file, { edit: 'setCells', at: 'S!A2', values: [[5]] })
    expect(shown(file, 'S!B2', 'S!C2')).toEqual([50, 6])
    expect(reopened(file.reader).sheets[0]?.parts.links).toMatchObject([{ to: 'https://example.com/' }])
  })
  for (const [says, formula, mark] of [['an array formula', '<f t="array" ref="B1:B2">A1:A2*10</f>', ''], ['a spilling formula', '<f t="array" ref="B1:B2">A1:A2*10</f>', ' cm="1"']] as const) it(`S15 ${says} without all its saved results fills its whole area`, () => {
    const rows = `<row r="1"><c r="A1"><v>1</v></c><c r="B1"${mark}>${formula}<v>10</v></c><c r="C1"><f>SUM(B1:B2)</f><v>30</v></c></row><row r="2"><c r="A2"><v>2</v></c></row>`
    const file = mark === '' ? one(rows) : loaded({ sheets: [{ name: 'S', rows }], workbook: { relations: related('md', 'metadata', 'metadata.xml') }, types: typed('xl/metadata.xml', 'metadata'), parts: { 'xl/metadata.xml': spillMarks } })
    expect(shown(file, 'S!B1', 'S!B2', 'S!C1')).toEqual([10, 20, 30])
    asked(file, { edit: 'setCells', at: 'S!A2', values: [[5]] })
    expect(shown(file, 'S!B1', 'S!B2', 'S!C1')).toEqual([10, 50, 60])
    expect(valueAt(reopened(file.reader), 'S!B2')).toBe(50)
  })
  for (const [main, full, clean] of [['application/vnd.ms-excel.sheet.macroEnabled.main+xml', 'xlsm', 'xlsx'], ['application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml', 'xltx', 'xlsx'], ['application/vnd.ms-excel.template.macroEnabled.main+xml', 'xltm', 'xlsx'], [undefined, 'xlsx', 'xlsx']] as const) it(`F05 a file leaves as the kind that it says it is: ${full}`, () => {
    const file = loaded({ sheets: [{ name: 'S', rows: '<row r="1"><c r="A1"><v>1</v></c></row>' }], ...(main === undefined ? {} : { workbook: { type: main } }) })
    asked(file, { edit: 'setCells', at: 'S!A1', values: [[2]] })
    const left = leaveAsOffice(file.reader, 'full', '2026-12-19T00:00:00Z'), plain = leaveAsOffice(file.reader, 'clean', '2026-12-19T00:00:00Z')
    if (isRefusal(left) || isRefusal(plain)) throw new Error('Expected both formats to export')
    const inside = OfficePackage.open(left.bytes).contentType('xl/workbook.xml') ?? ''
    expect([left.ending, plain.ending]).toEqual([full, clean])
    expect(inside.replace('.main+xml', '')).toBe(left.type.replace('.12', ''))
  })
  for (const [says, tag, inputs] of [['the only input', 'del1="1" r1="A1"', 'TABLE(,#REF!)'], ['the first of two', 'dt2D="1" dtr="1" del1="1" r1="A1" r2="A2"', 'TABLE(#REF!,A2)'], ['the second of two', 'dt2D="1" dtr="1" r1="A1" r2="A2" del2="true"', 'TABLE(A1,#REF!)'], ['an input that is not said', 'dtr="1" del1="1"', 'TABLE(#REF!,)']] as const) it(`S15 a sensitivity table without its input shows no number: ${says}`, () => {
    const file = one(`<row r="1"><c r="A1"><v>10</v></c><c r="D1"><f>A1*2</f><v>20</v></c></row><row r="2"><c r="A2"><v>1</v></c><c r="C2"><v>5</v></c><c r="D2"><f t="dataTable" ref="D2" ${tag}/><v>777</v></c></row>`)
    asked(file, { edit: 'setCells', at: 'S!C2', values: [[9]] })
    const cell = (): unknown => { const [sheet] = file.reader.sheets; return sheet === undefined ? undefined : [...sheet.filledRows.values()].flatMap((line) => [...line.values()]).find((c) => c.formula?.kind === 'data_table') }
    expect(cell()).not.toMatchObject({ result: { state: 'calculated' } })
    expect(sheetXml(file)).toContain(`<f t="dataTable" ref="D2" dt2D="${says.includes('two') ? 1 : 0}" dtr="${says === 'the only input' ? 0 : 1}"${says === 'the second of two' ? ' r1="A1" del2="1"' : says === 'the first of two' ? ' del1="1" r2="A2"' : ' del1="1"'}/>`)
    const back = opened(written(file.reader).bytes), [sheet] = back.sheets, again = sheet === undefined ? undefined : [...sheet.filledRows.values()].flatMap((line) => [...line.values()]).find((c) => c.formula?.kind === 'data_table')
    expect(again?.formula === undefined || sheet === undefined ? '' : formulaText(again.formula, { book: back, sheet })).toBe(inputs)
    expect(faultsIn(written(file.reader).bytes)).toEqual([])
  })
  it('S15 a sensitivity table says in the file that its input was deleted', () => {
    const file = one('<row r="1"><c r="A1"><v>10</v></c><c r="D1"><f>E1*2</f><v>20</v></c><c r="E1"><v>3</v></c></row><row r="2"><c r="C2"><v>5</v></c><c r="D2"><f t="dataTable" ref="D2" r1="A1"/><v>6</v></c></row>')
    asked(file, { edit: 'deleteColumns', columns: 'S!A:A' })
    expect(sheetXml(file)).toContain('<f t="dataTable" ref="C2" dt2D="0" dtr="0" del1="1"/>')
  })
})
