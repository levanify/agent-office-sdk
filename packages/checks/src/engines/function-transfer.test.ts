import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let count = 0
  return {
    context: () => ({
      now: '2026-12-20T11:00:00.000Z',
      author: 'owner',
      ids: { next: () => 'row' + ++count },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
type Book = ReturnType<typeof workbooks.create>
const read = (book: Book, address: string) =>
  value(value(book.range(address)).read()).cells.map((row) => row.map((cell) => cell.error ?? cell.value))
const exchange = (book: Book) => value(workbooks.importOffice(value(book.exportOffice()).bytes, 'Names.xlsx', host()))

it('S10 N05 refuses an accidental dependency capture while importing scoped functions and preserves an explicit replacement [cap:SH-44]', () => {
  const source = workbooks.create('Library', host()),
    target = workbooks.create('Target', host())
  try {
    value(
      source.edit([
        { edit: 'addSheet', name: 'Rates' },
        { edit: 'setName', name: 'Rate', means: '=10' },
        { edit: 'setName', name: 'UseRate', means: '=LAMBDA(x,x+Rate)' },
        { edit: 'setName', name: 'Plus', sheet: 'Rates', means: '=LAMBDA(x,x+Rates!$B$2)' },
      ]),
    )
    value(
      target.edit([
        { edit: 'setName', name: 'Rate', means: '=99' },
        { edit: 'setName', name: 'PLUS', sheet: 'Sheet1', means: '=LAMBDA(x,x-1)' },
        { edit: 'setCells', at: 'Sheet1!B2', values: [[8, '=Plus(2)']] },
      ]),
    )
    const rev = target.revision
    expect(target.importFunction(source, 'UseRate')).toHaveProperty('refused', 'unsupported')
    expect(target.importFunction(source, 'Plus', { sheet: 'Rates' })).toHaveProperty('refused', 'invalid')
    const map = { sheet: 'Rates', sheets: { Rates: 'Sheet1' } }
    expect(target.importFunction(source, 'Plus', map)).toHaveProperty('refused', 'name_taken')
    expect(target.revision).toBe(rev)
    expect(read(target, 'Sheet1!C2')).toEqual([[1]])
    value(target.importFunction(source, 'Plus', { ...map, onConflict: 'replace' }))
    expect(read(target, 'Sheet1!C2')).toEqual([[10]])
    value(target.undo())
    expect(read(target, 'Sheet1!C2')).toEqual([[1]])
    value(target.redo())
    expect(read(target, 'Sheet1!C2')).toEqual([[10]])
    const copy = exchange(target)
    try {
      value(copy.edit([{ edit: 'setCells', at: 'Sheet1!B2', values: [[11, '=Plus(2)', '=Plus(1,2)']] }]))
      expect(read(copy, 'Sheet1!C2:D2')).toEqual([[13, '#VALUE!']])
    } finally {
      copy.dispose()
    }
  } finally {
    source.dispose()
    target.dispose()
  }
})
