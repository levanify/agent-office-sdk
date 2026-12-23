import { isRefusal, type Refusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function host() {
  let count = 0
  return {
    context: () => ({
      now: '2026-12-23T11:00:00.000Z',
      author: 'owner',
      ids: { next: () => 'row' + ++count },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function value<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw Error(item.message)
  return item
}
const cutByExcel = [
    ['=SUM(ROW(B1:B6))', 21],
    ['=SUM(COLUMN(B1:D1))', 9],
    ['=MAX(ROW(B1:B6))', 6],
    ['=SUM(TRANSPOSE(B1:B6))', 93],
    ['=SUMPRODUCT(IF(A1:A6="x",B1:B6,0))', 59],
    ['=SUMPRODUCT(IFERROR(B1:B6,0))', 93],
    ['=SUMPRODUCT(IF(1,B1:B6*2))', 186],
    ['=SUMPRODUCT(INDEX(B1:B6,ROW(B1:B3)))', 50],
    ['=SUMPRODUCT(LET(q,B1:B6,q*2))', 186],
    ['=TEXTJOIN(",",TRUE,IF(A1:A6="x",B1:B6,""))', '12,30,17'],
    ['=TEXTJOIN(",",TRUE,LEN(A1:A6))', '1,1,1,1,1,1'],
    ['=LARGE(ROW(B1:B6),1)', 6],
    ['=ROWS(IFERROR(B1:B6,0))', 6],
    ['=TEXTJOIN("|",TRUE,TEXTSPLIT("a4b",C1:C6))', 'a|b'],
    ['=TEXTBEFORE("a4b",C1:C6)', 'a'],
    ['=TEXTAFTER("a4b",C1:C6)', 'b'],
  ] as const,
  wholeInExcel = [
    ['=SUM(B1:B6)', 93],
    ['=ROW(B1)', 1],
    ['=SUMPRODUCT(B1:B6,C1:C6)', 319],
    ['=SUMPRODUCT((A1:A6="x")*B1:B6)', 59],
    ['=SUMPRODUCT(LEN(A1:A6))', 6],
    ['=LOOKUP(2,1/(A1:A6="x"),B1:B6)', 17],
    ['=SUM(FILTER(B1:B6,A1:A6="x"))', 59],
    ['=SUM(INDEX(B1:C6,0,1))', 93],
    ['=SUM(MMULT(B1:C2,B3:C4))', 708],
  ] as const,
  all = [...cutByExcel, ...wholeInExcel]
const lines = [
  ['x', 12, 2.5],
  ['y', 8, 4],
  ['x', 30, 1.5],
  ['y', 5, 7],
  ['x', 17, 3],
  ['z', 21, 6],
]
function typed() {
  const book = workbooks.create('Whole ranges', host())
  value(
    book.edit([
      { edit: 'setCells', at: 'Sheet1!A1', values: lines },
      { edit: 'setCells', at: 'Sheet1!H1', values: all.map(([formula]) => [formula]) },
    ]),
  )
  return book
}
const marksIn = (bytes: Uint8Array): readonly boolean[] =>
  [...(OfficePackage.open(bytes).text('xl/worksheets/sheet1.xml') ?? '').matchAll(/<f\b([^>]*)>/g)].map(
    ([, about]) => about?.includes('t="array"') === true,
  )

it('N05 marks a formula in XLSX exactly where Excel would cut its ranges to one cell [cap:SH-73]', () => {
  const book = typed(),
    cells = value(value(book.range('Sheet1!H1:H' + all.length)).read()).cells.flat()
  expect(cells.map((cell) => ('value' in cell ? cell.value : cell))).toEqual(all.map(([, result]) => result))
  expect(marksIn(value(book.exportOffice()).bytes)).toEqual([
    ...cutByExcel.map(() => true),
    ...wholeInExcel.map(() => false),
  ])
})
it('N05 marks an ordinary formula of an uploaded file once somebody enters it again', () => {
  const source = workbooks.create('Earlier', host())
  value(source.edit([{ edit: 'setCells', at: 'Sheet1!B1', values: [[12], [8], [30]] }]))
  value(source.edit([{ edit: 'setCells', at: 'Sheet1!H1', values: [['=SUM(ROW(B1:B3))']] }]))
  const file = OfficePackage.open(value(source.exportOffice()).bytes),
    part = 'xl/worksheets/sheet1.xml',
    ordinary = (file.text(part) ?? '').replace(/ cm="1"/, '').replace(/<f t="array"[^>]*>/, '<f>')
  file.setBytes(part, new TextEncoder().encode(ordinary))
  const book = value(workbooks.importOffice(file.save(), 'Earlier.xlsx', host()))
  expect(marksIn(value(book.exportOffice()).bytes)).toEqual([false])
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!H1', values: [['=SUM(ROW(B1:B3))']] }]))
  expect(marksIn(value(book.exportOffice()).bytes)).toEqual([true])
})
it('N05 marks a list among the cases of SWITCH, whose result only Excel knows', () => {
  const book = workbooks.create('Cases', host())
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!H1', values: [['=SUMPRODUCT(SWITCH(8,B1:B6,1,0))']] }]))
  expect(marksIn(value(book.exportOffice()).bytes)).toEqual([true])
})
