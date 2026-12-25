import { expect, it } from 'vitest'
import { madeFile, opened } from '../file/made-file.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { worked } from '../calculator/worked-workbook.ts'
import { atNine, contextOf, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'

const book = (rows: string, more: { readonly after?: string } = {}): OpenSheet =>
  openSheet(
    saveSnapshot(
      opened(
        madeFile({
          sheets: [
            { name: 'Plan', rows, ...more },
            { name: 'Cover', rows: '<row r="1"><c r="A1"><v>1</v></c></row>' },
          ],
        }),
      ),
    ),
  )
const number = (at: string, value: number, formula = ''): string =>
  `<c r="${at}">${formula === '' ? '' : `<f>${formula}</f>`}<v>${value}</v></c>`
const doing = (file: OpenSheet, edit: Readonly<Record<string, unknown>> & { readonly edit: string }): string => {
  const tried = file.request([edit], contextOf(), atNine)
  return 'refusal' in tried ? tried.refusal.refused : 'done'
}
const result = (formula: string, cells: Parameters<typeof worked>[0] = {}) =>
  worked({ ...cells, H1: `=${formula}` }).value('H1')
const mostlyEmpty = { A2: 3, A900000: 5 }
const stateOf = (formula: string): string | undefined => worked({ ...mostlyEmpty, H1: `=${formula}` }).state('H1')

it('N05 reads the day and the month of a date that is written without a year [cap:FN-DAY] [cap:FN-MONTH]', () => {
  expect([result('DAY("March 5")'), result('MONTH("5 March")')]).toEqual([5, 3])
})
it('T06 stops a search for the nearest value that would look through too many empty cells [cap:FN-MATCH] [cap:FN-VLOOKUP] [cap:FN-LOOKUP] [cap:SH-33]', () => {
  expect(
    [
      'SUM(MATCH(SEQUENCE(400,,3,0),A2:A1048576))',
      'SUM(VLOOKUP(SEQUENCE(400,,3,0),A2:A1048576,1))',
      'SUM(LOOKUP(SEQUENCE(400,,3,0),A2:A1048576))',
    ].map(stateOf),
  ).toEqual(['missing', 'missing', 'missing'])
})
it('T06 stops a search along a row that would look through too many empty cells [cap:FN-HLOOKUP]', () => {
  expect(worked({ B1: 3, XEZ1: 5, A3: '=SUM(HLOOKUP(SEQUENCE(20000,,3,0),B1:XFD1,1))' }).state('A3')).toBe('missing')
})
it('T06 counts the numbers that RANDARRAY makes and the long formats of TEXT as work [cap:FN-RANDARRAY] [cap:FN-TEXT]', () => {
  expect(
    [
      'ROWS(MAP(SEQUENCE(40),LAMBDA(n,ROWS(RANDARRAY(1000,1000)))))',
      'SUMPRODUCT(LEN(TEXT(SEQUENCE(600),REPT("ab",16000))))',
    ].map(stateOf),
  ).toEqual(['missing', 'missing'])
})
it('N05 starts REDUCE and SCAN with the first value when no start is given [cap:FN-REDUCE] [cap:FN-SCAN]', () => {
  expect([result('REDUCE(,{2,3,4},LAMBDA(a,b,a*b))'), result('ARRAYTOTEXT(SCAN(,{2,3,4},LAMBDA(a,b,a*b)))')]).toEqual([
    24,
    '2, 6, 24',
  ])
})
it('N05 groups lists by their rows and by their columns [cap:FN-GROUPBY] [cap:FN-PIVOTBY] [cap:FN-PERCENTOF]', () => {
  expect([
    result('ARRAYTOTEXT(GROUPBY({"y";"x";"y"},{1;2;3},SUM))'),
    result('ARRAYTOTEXT(PIVOTBY({"x";"y";"x"},{"p";"q";"q"},{1;2;3},SUM,,0,,0))'),
    result('PERCENTOF({1;2},{1;2;5})'),
  ]).toEqual(['x, 2, y, 4, Total, 6', ', p, q, x, 1, 3, y, , 2', 0.375])
})
it('N05 finds, takes out and replaces text by a pattern [cap:FN-REGEXTEST] [cap:FN-REGEXEXTRACT] [cap:FN-REGEXREPLACE]', () => {
  expect([
    result('REGEXTEST("alfalfa","[b-e]")'),
    result('REGEXEXTRACT("DylanWilliams","[A-Z][a-z]+")'),
    result('REGEXREPLACE("555-4195","\\d{3}","***")'),
  ]).toEqual([false, 'Dylan', '***-***5'])
})
it('N05 leaves out the empty ends of a range, and tells an input that is there [cap:FN-TRIMRANGE] [cap:FN-ISOMITTED]', () => {
  expect([result('ROWS(TRIMRANGE(A1:A9))', { A1: 1, A3: 2 }), result('ISOMITTED(1)')]).toEqual([3, false])
})
it('S28 draws a shape of Excel that is not a rectangle, with its own colour [cap:CMD-SPREADSHEET-ADD-SHAPE]', () => {
  const file = book(`<row r="1">${number('A1', 1)}</row>`)
  expect(doing(file, { edit: 'addShape', kind: 'triangle', at: 'Plan!B2', look: { fill: { theme: 'accent2' } } })).toBe(
    'done',
  )
})
it('S06 inserts as many columns as are named [cap:CMD-SPREADSHEET-INSERT-COLUMNS]', () => {
  const file = book(`<row r="1">${number('A1', 1)}${number('B1', 2)}</row>`)
  expect(doing(file, { edit: 'insertColumns', before: 'Plan!B:C' })).toBe('done')
  expect(file.reader.sheetNamed('Plan')?.used.columns).toBe(4)
})
it('F11 takes the new number of a data provider and keeps its formula [cap:CMD-SPREADSHEET-CONFIRM-RESULTS]', () => {
  const file = book(`<row r="1">${number('B1', 101.5, '_xll.BDP(&quot;AAPL&quot;,&quot;PX_LAST&quot;)')}</row>`)
  expect(doing(file, { edit: 'confirmResults', values: [{ place: 'Plan!B1', value: 99 }] })).toBe('done')
})
it('S01 copies a sheet of a workbook that has buttons on another one [cap:CMD-SPREADSHEET-COPY-SHEET]', () => {
  const control =
      '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14"><controls><mc:AlternateContent><mc:Choice Requires="x14"><control shapeId="1025" r:id="p" name="Button 1"><controlPr defaultSize="0"><anchor moveWithCells="1"><from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></from><to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></to></anchor></controlPr></control></mc:Choice></mc:AlternateContent></controls></mc:Choice></mc:AlternateContent>',
    file = book(`<row r="1">${number('A1', 1)}</row>`, { after: control })
  expect(doing(file, { edit: 'copySheet', sheet: 'Cover' })).toBe('done')
})
