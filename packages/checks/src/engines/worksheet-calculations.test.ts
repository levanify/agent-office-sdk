import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function host() {
  let next = 0
  return { context: () => ({ now: '2026-12-20T09:00:00.000Z', author: 'local', ids: { next: () => 'local' + ++next }, linked: () => undefined, upload: () => undefined }) }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Book = ReturnType<typeof workbooks.create>
const cells = (book: Book, at: string) => done(done(book.range('Sheet1!' + at)).read()).cells.map((row) => row.map((c) => c.error ?? c.value ?? null))
function verify(book: Book, check: (session: Book) => void): void {
  const saved = workbooks.open(done(book.save()), host())
  const imported = done(workbooks.importOffice(done(book.exportOffice()).bytes, 'Review.xlsx', host()))
  for (const copy of [book, saved, imported]) {
    try { check(copy) } finally { copy.dispose() }
  }
}

it('N05 includes hidden numbers and ignores text and empty cells in aggregate ranges [cap:SH-31]', () => {
  const book = workbooks.create('Totals', host())
  done(book.edit([
    { edit: 'setCells', at: 'Sheet1!A1', values: [[3], [7], [null], ['label'], [11]] },
    { edit: 'setHidden', rows: 'Sheet1!2:2', hidden: true },
    { edit: 'setCells', at: 'Sheet1!C1', values: [['=SUM(A1:A5)', '=AVERAGE(A1:A5)', '=COUNT(A1:A5)']] },
  ]))
  verify(book, (copy) => {
    expect(cells(copy, 'C1:E1')).toEqual([[21, 7, 3]])
    done(copy.edit([{ edit: 'setCells', at: 'Sheet1!A2', values: [[null]] }]))
    expect(cells(copy, 'C1:E1')).toEqual([[14, 7, 2]])
    done(copy.undo())
    expect(cells(copy, 'C1:E1')).toEqual([[21, 7, 3]])
  })
})

it('N05 selects formatted values across leap day without evaluating the unused division [cap:SH-32]', () => {
  const book = workbooks.create('Dates', host())
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[
    '=IF(DATE(2024,3,0)=DATE(2024,2,29),TEXT(3.5,"0.00"),1/0)',
    '=IF(TRUE,TEXT(DATE(2024,2,29)+1,"yyyy-mm-dd"),1/0)',
    '=IF(FALSE,1/0,TEXT(DATE(2023,2,29),"yyyy-mm-dd"))',
  ]] }]))
  verify(book, (copy) => { expect(cells(copy, 'A1:C1')).toEqual([['3.50', '2024-03-01', '2023-03-01']]) })
})

it('N05 distinguishes exact, approximate, reverse duplicate and absent keys [cap:SH-33]', () => {
  const book = workbooks.create('Keys', host())
  done(book.edit([
    { edit: 'setCells', at: 'Sheet1!A1', values: [[1, 'first'], [2, 'second'], [2, 'repeat'], [4, 'last']] },
    { edit: 'setCells', at: 'Sheet1!C1', values: [
      ['=VLOOKUP(2,A1:B4,2,FALSE)', '=MATCH(3,A1:A4,1)', '=INDEX(B1:B4,MATCH(4,A1:A4,0))'],
      ['=XLOOKUP(9,A1:A4,B1:B4,"missing")', '=XLOOKUP(2,A1:A4,B1:B4,"none",0,-1)', '=XLOOKUP(2,A1:A4,B1:B4)'],
    ] },
  ]))
  verify(book, (copy) => { expect(cells(copy, 'C1:E2')).toEqual([['second', 3, 'last'], ['missing', 'repeat', 'second']]) })
})

it('N12 grows and shrinks a sorted distinct spill and recalculates the range consumer [cap:SH-34] [cap:SH-39]', () => {
  const book = workbooks.create('Distinct', host())
  done(book.edit([
    { edit: 'setCells', at: 'Sheet1!A1', values: [[7], [3], [7], [-2], [5]] },
    { edit: 'setCells', at: 'Sheet1!C1', values: [['=SORT(UNIQUE(FILTER(A1:A5,A1:A5>0)))', '=SUM(C1#)']] },
  ]))
  verify(book, (copy) => {
    const before = [[3, 15], [5, null], [7, null], [null, null]], grown = [[3, 26], [5, null], [7, null], [11, null]]
    expect(cells(copy, 'C1:D4')).toEqual(before)
    done(copy.edit([{ edit: 'setCells', at: 'Sheet1!A4', values: [[11]] }]))
    expect(cells(copy, 'C1:D4')).toEqual(grown)
    done(copy.undo())
    expect(cells(copy, 'C1:D4')).toEqual(before)
    done(copy.redo())
    expect(cells(copy, 'C1:D4')).toEqual(grown)
  })
})
