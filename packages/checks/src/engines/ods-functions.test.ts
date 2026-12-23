import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { textOfBytes, unpackFiles } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { odsInput } from './ods-input.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const host = { context: shelfContext }
type Book = ReturnType<typeof workbooks.create>
const cells = (book: Book, at: string) => accepted(accepted(book.range(at)).read()).cells
const open = (bytes: Uint8Array) => accepted(workbooks.importOffice(bytes, 'Plan.ods', host))
const content = (bytes: Uint8Array) => textOfBytes(unpackFiles(bytes).get('content.xml') ?? new Uint8Array())
const model = [
  ['=VLOOKUP("Bo*",A1:B3,2,FALSE)', 'of:=VLOOKUP(&quot;Bo*&quot;;[.A1:.B3];2;FALSE)', 20],
  [
    '=SUMIFS(B1:B3,A1:A3,"*n*",B1:B3,">5")',
    'of:=SUMIFS([.B1:.B3];[.A1:.A3];&quot;*n*&quot;;[.B1:.B3];&quot;&gt;5&quot;)',
    10,
  ],
  ['=INDEX(B:B,MATCH(30,B:B,0))', 'of:=INDEX([.B:.B];MATCH(30;[.B:.B];0))', 30],
  ['=ROUND(PMT(0.05/12,360,-B3),4)', 'of:=ROUND(PMT(0.05/12;360;-[.B3]);4)', 0.161],
  ['=IFS(B1>15,"high",TRUE,"low")', 'of:=COM.MICROSOFT.IFS([.B1]&gt;15;&quot;high&quot;;TRUE;&quot;low&quot;)', 'low'],
  ['=ROUND(NORMSDIST(1),6)', 'of:=ROUND(LEGACY.NORMSDIST(1);6)', 0.841345],
  ['=SUM(1:1)', 'of:=SUM([.1:.1])', 10],
  ['=XLOOKUP("Cy",A1:A3,B1:B3)', 'of:=COM.MICROSOFT.XLOOKUP(&quot;Cy&quot;;[.A1:.A3];[.B1:.B3])', 30],
] as const
it('F01 N05 keeps lookup, criteria, finance and newer functions live through ODS under their OpenDocument names [cap:SH-79]', () => {
  const book = workbooks.create('Plan', host)
  accepted(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['ann', 10],
          ['Bob', 20],
          ['Cy', 30],
        ],
      },
      { edit: 'setCells', at: 'Sheet1!D2', values: model.map(([formula]) => [formula]) },
    ]),
  )
  const at = `Sheet1!D2:D${model.length + 1}`,
    answers = () => model.map((line) => [line[2]])
  expect(cells(book, at).map((row) => row.map((cell) => cell.value))).toEqual(answers())
  const output = accepted(book.exportOds()),
    text = content(output.bytes)
  expect(output.notes?.join(' ')).not.toContain('cached')
  for (const [, written] of model) expect(text).toContain(`table:formula="${written}"`)
  expect(text).toContain('table:use-wildcards="true"')
  const again = open(output.bytes)
  expect(cells(again, at).map((row) => row.map((cell) => cell.formula))).toEqual(model.map(([formula]) => [formula]))
  accepted(again.edit([{ edit: 'setCells', at: 'Sheet1!B1', values: [[16], [25]] }]))
  expect(cells(again, at).map((row) => row[0]?.value)).toEqual([25, 16, 30, 0.161, 'high', 0.841345, 16, 30])
  book.dispose()
  again.dispose()
})
it('F02 F06 freezes a function that means something else in the other file, in both directions [cap:SH-79]', () => {
  const book = workbooks.create('Plan', host)
  accepted(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[7, '=INDIRECT("A1")', '=CEILING(-2.5,-2)']] }]))
  const output = accepted(book.exportOds()),
    text = content(output.bytes)
  expect(output.notes?.join(' ')).toContain('cached')
  expect(text).not.toContain('INDIRECT')
  expect(text).toContain('of:=COM.MICROSOFT.CEILING(-2.5;-2)')
  const cell = (formula: string, value: number) =>
      `<table:table-cell table:formula="${formula}" office:value-type="float" office:value="${value}"/>`,
    other = open(
      odsInput({
        tables: `<table:table table:name="Plan"><table:table-row>${cell('of:=CEILING(-2.5;-2)', -2)}${cell('of:=FINV(0.95;3;4)', 6.59)}${cell('of:=LEGACY.FINV(0.05;3;4)', 6.59)}</table:table-row></table:table>`,
      }),
    )
  expect(cells(other, 'Plan!A1:C1').map((row) => row.map((one) => one.formula))).toEqual([
    [undefined, '=F.INV(0.95,3,4)', '=FINV(0.05,3,4)'],
  ])
  expect(cells(other, 'Plan!A1')[0]?.[0]?.value).toBe(-2)
  expect(other.notes.join(' ')).toContain('cached')
  book.dispose()
  other.dispose()
})
it('F02 N05 reads one-cell matrix formulas and plain lookups of other programs, and freezes a wider matrix [cap:SH-79]', () => {
  const amount = (value: number) => `<table:table-cell office:value-type="float" office:value="${value}"/>`,
    cell = (formula: string, value: number, spans = '') =>
      `<table:table-cell table:formula="${formula}"${spans} office:value-type="float" office:value="${value}"/>`,
    size = (columns: number) =>
      ` table:number-matrix-columns-spanned="${columns}" table:number-matrix-rows-spanned="1"`,
    row = (...cells: readonly string[]) => `<table:table-row>${cells.join('')}</table:table-row>`,
    book = open(
      odsInput({
        tables: `<table:table table:name="Plan">${row(amount(2), amount(5), cell('of:=SUM([.A1:.A2]*[.B1:.B2])', 31, size(1)), cell('of:=[.A1:.B1]*2', 4, size(2)), amount(10))}${row(amount(3), amount(7), cell('of:=INDEX([.B:.B];MATCH(3;[.A:.A];0))', 7))}</table:table>`,
      }),
    )
  accepted(
    book.edit([
      { edit: 'setCells', at: 'Plan!A1', values: [[4, 6]] },
      { edit: 'setCells', at: 'Plan!B2', values: [[8]] },
    ]),
  )
  expect(cells(book, 'Plan!C1:C2').map((line) => line[0]?.value)).toEqual([48, 8])
  expect(cells(book, 'Plan!D1:E1').map((line) => line.map((one) => [one.formula, one.value]))).toEqual([
    [
      [undefined, 4],
      [undefined, 10],
    ],
  ])
  expect(book.notes.join(' ')).toContain('cached')
  const again = open(accepted(book.exportOds()).bytes)
  accepted(again.edit([{ edit: 'setCells', at: 'Plan!A1', values: [[1]] }]))
  expect(cells(again, 'Plan!C1:C2').map((line) => line[0]?.value)).toEqual([30, 8])
  book.dispose()
  again.dispose()
})
