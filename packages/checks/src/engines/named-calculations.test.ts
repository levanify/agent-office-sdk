import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let count = 0
  return { context: () => ({ now: '2026-12-20T11:00:00.000Z', author: 'owner', ids: { next: () => 'row' + ++count }, linked: () => undefined, upload: () => undefined }) }
}
type Book = ReturnType<typeof workbooks.create>
const read = (book: Book, address: string) => value(value(book.range(address)).read()).cells.map((row) => row.map((cell) => cell.error ?? cell.value))
const exchange = (book: Book) => value(workbooks.importOffice(value(book.exportOffice()).bytes, 'Names.xlsx', host()))

it('N05 S10 calls a saved lambda with nested captures in map, fold and scan after native exchange', () => {
  const book = workbooks.create('Functions', host())
  value(book.edit([{ edit: 'setName', name: 'Twice', means: '=LAMBDA(n,n*2)' }]))
  const apply = (current: Book) => {
    value(current.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[2], [4], [7]] }]))
    value(current.edit([{ edit: 'setCells', at: 'Sheet1!C1', values: [[
      '=LET(k,3,MAP(A1:A3,LAMBDA(x,LET(y,Twice(x),y+k))))',
      '=REDUCE(0,A1:A3,LAMBDA(total,x,total+Twice(x)))',
      '=SCAN(0,A1:A3,LAMBDA(total,x,total+Twice(x)))',
    ]] }]))
    expect(read(current, 'Sheet1!C1:E3')).toEqual([[7, 26, 4], [11, undefined, 12], [17, undefined, 26]])
  }
  apply(exchange(book))
  apply(book)
  const copy = exchange(book)
  value(copy.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[3]] }]))
  expect(read(copy, 'Sheet1!C1:E1')).toEqual([[9, 28, 6]])
})

it('S10 N05 follows scoped shadowing, deletion, cross-tab rename and undo', () => {
  const book = workbooks.create('Scoped', host())
  value(book.edit([{ edit: 'addSheet', name: 'North' }, { edit: 'setCells', at: 'North!A1', values: [[10]] }]))
  value(book.edit([{ edit: 'setName', name: 'Basis', means: 'North!$A$1' }, { edit: 'setName', sheet: 'North', name: 'Basis', means: '=33' }]))
  value(book.edit([{ edit: 'setCells', at: 'North!B1', values: [['=Basis']] }, { edit: 'setCells', at: 'Sheet1!B1', values: [['=Basis']] }]))
  value(book.edit([{ edit: 'renameSheet', sheet: 'North', name: 'Main desk' }]))
  const copy = exchange(book)
  expect(read(copy, "'Main desk'!B1")).toEqual([[33]])
  expect(read(copy, 'Sheet1!B1')).toEqual([[10]])
  value(copy.edit([{ edit: 'deleteName', name: 'Basis', sheet: 'Main desk' }]))
  expect(read(copy, "'Main desk'!B1")).toEqual([[10]])
  value(copy.undo())
  expect(read(copy, "'Main desk'!B1")).toEqual([[33]])
})

it('N10 applies the stopping tolerance or iteration count to convergent and divergent formulas', () => {
  for (const [formula, expected] of [['=A1/2+1', 1.984375], ['=A1+1', 7]] as const) {
    const book = workbooks.create('Iteration', host())
    value(book.edit([{ edit: 'setCalculation', loops: true, loopCount: 7, loopChange: 0.0001 }]))
    value(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[formula]] }]))
    expect(read(book, 'Sheet1!A1')).toEqual([[expected]])
  }
})

it('N05 S10 imports a callable with an explicit sheet mapping, guards local collisions and checks arity', () => {
  const source = workbooks.create('Functions', host()), name = 'PlusTax'
  value(source.edit([{ edit: 'addSheet', name: 'Rates' }, { edit: 'setCells', at: 'Rates!B2', values: [[5]] }]))
  value(source.edit([{ edit: 'setName', name, means: '=LAMBDA(x,x+Rates!$B$2)' }]))
  const opened = exchange(source), destination = workbooks.create('Destination', host())
  expect(value(opened.namedFunctions())).toMatchObject([{ name, parameters: ['x'] }])
  expect(destination.importFunction(opened, name)).toHaveProperty('refused', 'invalid')
  value(destination.edit([{ edit: 'addSheet', name: 'Local rates' }, { edit: 'setCells', at: "'Local rates'!B2", values: [[17]] }]))
  const sheets = { Rates: 'Local rates' }
  value(destination.importFunction(opened, name, { sheets }))
  expect(destination.importFunction(opened, name, { sheets })).toHaveProperty('refused', 'name_taken')
  value(destination.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['=PlusTax(8)', '=PlusTax(1,2)']] }]))
  expect(read(destination, 'Sheet1!A1:B1')).toEqual([[25, '#VALUE!']])
  const copy = exchange(destination)
  value(copy.edit([{ edit: 'setCells', at: "'Local rates'!B2", values: [[10]] }]))
  expect(read(copy, 'Sheet1!A1')).toEqual([[18]])
  value(copy.importFunction(opened, name, { sheets: { Rates: 'Sheet1' }, onConflict: 'replace' }))
  expect(read(copy, 'Sheet1!A1')).toEqual([[8]])
  value(copy.undo())
  expect(read(copy, 'Sheet1!A1')).toEqual([[18]])
})
