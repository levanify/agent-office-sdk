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

it('S10 N05 recovers callable signatures and distinct direct dependencies after XLSX exchange [cap:SH-48]', () => {
  const book = workbooks.create('Prices', host())
  const name = 'AO_Sales_Gross_v1',
    signature = {
      package: 'Sales',
      version: 1,
      parameters: [
        { name: 'unitPrice', type: 'number' },
        { name: 'units', type: 'number' },
      ],
      returns: 'number',
    } as const
  const registration = { edit: 'setName', name, signature, means: '=ROUND(MAX(unitPrice,0)*MAX(units,0),2)' } as const
  const metadata = {
    ...signature,
    functions: ['ROUND', 'MAX'],
    limits: { parameters: 8, characters: 512, tokens: 128 },
  }
  const inspect = (current: Book) => value(current.outline()).outline.find((row) => row.place === name)
  try {
    value(book.edit([registration]))
    value(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[7.25, 3, '=AO_Sales_Gross_v1(A1,B1)']] }]))
    expect(read(book, 'Sheet1!C1')).toEqual([[21.75]])
    expect(inspect(book)).toHaveProperty('registeredFunction', metadata)
    expect(inspect(book)).not.toHaveProperty('namedFunction')
    const copy = exchange(book)
    try {
      expect(inspect(copy)).toHaveProperty('registeredFunction', metadata)
      expect(copy.edit([registration])).toHaveProperty('refused', 'name_taken')
      value(copy.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[-1]] }]))
      expect(read(copy, 'Sheet1!C1')).toEqual([[0]])
      value(copy.edit([{ edit: 'deleteName', name }]))
      expect(inspect(copy)).toBeUndefined()
      expect(read(copy, 'Sheet1!C1')).toEqual([['#NAME?']])
      value(copy.undo())
      expect(inspect(copy)).toHaveProperty('registeredFunction', metadata)
      expect(read(copy, 'Sheet1!C1')).toEqual([[0]])
      value(copy.redo())
      expect(read(copy, 'Sheet1!C1')).toEqual([['#NAME?']])
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
