import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { formulasInCopy, type CopyKind } from './binary-operands.ts'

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
const inExcel = {
    'SUMPRODUCT(B1:B6,C1:C6)': 'range A, range A, call V',
    'SUMPRODUCT((A1:A6="x")*B1:B6)': 'range A, range A, call V',
    'SUMPRODUCT(--(A1:A6="x"),B1:B6)': 'range A, range A, call V',
    'SUMPRODUCT(Ships,C1:C6)': 'name A, range A, call V',
    'SUMPRODUCT(ABS(B1:B6))': 'range A, call A, call V',
    'SUMPRODUCT((YEAR(B1:B6)=1900)*C1:C6)': 'range A, call A, range A, call V',
    'SUMPRODUCT(1/COUNTIF(A1:A6,A1:A6))': 'range R, range A, call A, call V',
    'SUMPRODUCT(MOD(ROW(B1:B6),2)*B1:B6)': 'range R, call A, call A, range A, call V',
    'SUMPRODUCT(MAX((A1:A6="x")*B1:B6))': 'range A, range A, call A, call V',
    'SUMPRODUCT(IF(1,B1:B6))': 'range R, call A, call V',
    'SUMPRODUCT(INDEX(B1:B6,0,1),C1:C6)': 'range R, call A, range A, call V',
    'SUMPRODUCT(LARGE(B1:B6,ROW(B1:B3)))': 'range R, range R, call A, call A, call V',
    'SUMXMY2(B1:B6*2,C1:C6)': 'range A, range A, call V',
    'LOOKUP(12,D1:D6,B1:B6)': 'range R, range R, call V',
    'LOOKUP(2,1/(A1:A6="x"),B1:B6)': 'range A, range R, call V',
    'NPV(D1,B1,C1:C6)': 'cell V, cell R, range R, call V',
    'LARGE(B1:B6,2)': 'range R, call V',
    'SMALL(B1:B6,2)': 'range R, call V',
    'SUBTOTAL(9,B1:B6)': 'range R, call V',
    'SUM(INDEX(B1:C6,0,1))': 'range R, call R, call V',
    'SUM(INDEX(B1:B6,MATCH("y",A1:A6,0)))': 'range R, range R, call V, call R, call V',
    'SUM(IF(B1>10,INDEX(B1:C6,0,1),C1:C6))': 'cell V, range R, call R, range R, call R, call V',
    'SUM(CHOOSE(2,B1:B6,C1:C6))': 'range R, range R, call R, call V',
    'COUNTIF(INDEX(B1:C6,0,1),">10")': 'range R, call R, call V',
    'INDEX(B1:C6,3,2)': 'range R, call V',
    'IF(B1>10,B2,C2)': 'cell V, cell R, cell R, call V',
    'T(A1)': 'cell R, call V',
    'MODE(H1:H6)': 'range A, call V',
    'ROUND(SUM(B1:B6)/3,2)': 'range R, call V, call V',
  } as const,
  cutByExcel = [
    'SUMPRODUCT(IF(A1:A6="x",B1:B6,0))',
    'SUMPRODUCT(IF(1,B1:B6*2))',
    'SUMPRODUCT(INDEX(B1:B6,ROW(B1:B3)))',
    'SUMPRODUCT(VLOOKUP(E2:E3,E1:F4,2,FALSE))',
    'SUM(INDEX(B1:C6,0,1)*2)',
    'SUM(ROW(B1:B6))',
    'ROWS(IF(A1:A6="x",B1:B6,0))',
    'ROWS(INDEX(B1:C6,D1:D6,1))',
    'COLUMNS(CHOOSE(H1:H6,B1:C6,B1:B6))',
    'DSUM(IF(H1:H6>0,E1:F4),2,E1:E2)',
  ] as const
const letters = { reference: 'R', value: 'V', array: 'A' } as const
function classesIn(kind: CopyKind) {
  const book = workbooks.create('Classes', host()),
    formulas = [...Object.keys(inExcel), ...cutByExcel]
  try {
    value(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['x', 12, 2.5, 0.1, 'Name', 'Age', -9, 1],
            ['y', 8, 4, 0.2, 'Ann', 30, 3, 2],
            ['x', 30, 1.5, 0.3, 'Bob', 41, 4, 2],
            ['y', 5, 7, 0.4, 'Ann', 52, 5, 3],
            ['x', 17, 3, 0.5, null, null, 6, 4],
            ['z', 21, 6, 0.6, null, null, 7, 5],
          ],
        },
        { edit: 'setName', name: 'Ships', means: 'Sheet1!$B$1:$B$6' },
        { edit: 'setCells', at: 'Sheet1!K1', values: formulas.map((formula) => ['=' + formula]) },
      ]),
    )
    const copy = value(kind === 'xls' ? book.exportXls() : book.exportXlsb()),
      written = formulasInCopy(copy.bytes, kind)
    return Object.fromEntries(
      formulas.map((formula, i) => [
        formula,
        written
          .get(i + 1 + '/11')
          ?.map(({ what, as }) => what + ' ' + letters[as])
          .join(', ') ?? 'a number',
      ]),
    )
  } finally {
    book.dispose()
  }
}
const expected = { ...inExcel, ...Object.fromEntries(cutByExcel.map((formula) => [formula, 'a number'])) } as const
it('F01 marks every input of an XLS formula as Excel does, and keeps the number where Excel would cut a range [cap:SH-75]', () => {
  expect(classesIn('xls')).toEqual(expected)
})
it('F01 marks every input of an XLSB formula as Excel does, and keeps the number where Excel would cut a range [cap:SH-78]', () => {
  expect(classesIn('xlsb')).toEqual(expected)
})
