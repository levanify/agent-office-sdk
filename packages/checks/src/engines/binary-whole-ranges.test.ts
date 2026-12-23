import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { formulasInCopy, type CopyKind, type Operand } from './binary-operands.ts'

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
const whole = [
    ['SUMPRODUCT(B2:B5,C2:C5)', 300],
    ['SUMPRODUCT((A2:A5="x")*B2:B5)', 4],
    ['SUMPRODUCT(--(A2:A5="x"),B2:B5)', 4],
    ['SUMPRODUCT(Sales,C2:C5)', 300],
    ['SUMPRODUCT(ABS(D2:D5))', 190],
    ['SUM(IF(B2>0,B2:B5,C2:C5))', 10],
    ['SUM(INDEX(B2:C5,0,1))', 10],
    ['SUM(CHOOSE(2,B2:B5,C2:C5))', 100],
    ['NPV(0,D2:D5)', -10],
    ['LARGE(B2:B5,2)', 3],
    ['SMALL(B2:B5,2)', 2],
    ['LOOKUP(3,B2:B5,C2:C5)', 30],
    ['SUBTOTAL(9,B2:B5)', 10],
    ['N(B2:B5)', 1],
    ['SUM(ROW(B2:B5))', 14],
  ] as const,
  safe = [
    ['SUM(B2:B5)', 10],
    ['SUM(Sales)', 10],
    ['SUMIF(A2:A5,"x",B2:B5)', 4],
    ['VLOOKUP(3,B2:C5,2,FALSE)', 30],
    ['INDEX(B2:C5,2,2)', 20],
    ['IF(B2>0,B3,C3)', 2],
    ['ROUND(B2*C2,0)', 10],
  ] as const
function copied(kind: CopyKind) {
  const book = workbooks.create('Ranges', host()),
    all = [...whole, ...safe]
  try {
    value(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A2',
          values: [
            ['x', 1, 10, -100],
            ['y', 2, 20, 20],
            ['x', 3, 30, 30],
            ['y', 4, 40, 40],
          ],
        },
        { edit: 'setName', name: 'Sales', means: 'Sheet1!$B$2:$B$5' },
        { edit: 'setCells', at: 'Sheet1!F2', values: all.map(([formula]) => ['=' + formula]) },
      ]),
    )
    const copy = value(kind === 'xls' ? book.exportXls() : book.exportXlsb()),
      formulas = formulasInCopy(copy.bytes, kind),
      again = value(workbooks.importOffice(copy.bytes, 'Ranges.' + kind, host()))
    try {
      const cells = value(value(again.range('Sheet1!F2:F' + (all.length + 1))).read()).cells
      return {
        notes: copy.notes?.join(' ') ?? '',
        cells: all.map(([formula, answer], i) => ({
          formula,
          answer,
          value: cells[i]?.[0]?.value,
          operands: formulas.get(i + 2 + '/6'),
        })),
      }
    } finally {
      again.dispose()
    }
  } finally {
    book.dispose()
  }
}
const givesRange: ReadonlySet<number | undefined> = new Set([1, 8, 24, 29, 100])
const cut = (operands: readonly Operand[] = []): boolean =>
  operands
    .slice(0, -1)
    .some(
      ({ what, as, id }) =>
        as === 'value' && (what === 'range' || what === 'name' || (what === 'call' && givesRange.has(id))),
    )
function checked(kind: CopyKind) {
  const { cells, notes } = copied(kind),
    names = (some: typeof cells) => some.map(({ formula }) => formula),
    lost = cells.filter(({ operands }) => operands === undefined)
  return {
    wrong: names(cells.filter((cell) => cell.value !== cell.answer)),
    cut: names(cells.filter(({ operands }) => cut(operands))),
    lostWithoutNeed: names(cells.slice(whole.length).filter((cell) => lost.includes(cell))),
    isSaid: lost.length === 0 || notes.includes('converted to cached values'),
  }
}
const right = { wrong: [], cut: [], lostWithoutNeed: [], isSaid: true } as const
it('F01 never lets an XLS copy cut a whole range to the one cell beside its formula [cap:SH-75]', () => {
  expect(checked('xls')).toEqual(right)
})
it('F01 never lets an XLSB copy cut a whole range to the one cell beside its formula [cap:SH-78]', () => {
  expect(checked('xlsb')).toEqual(right)
})
