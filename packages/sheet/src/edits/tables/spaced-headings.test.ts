import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { workbooks } from '../../public.ts'

function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
it('S14 makes a table without changing the headings, finds them without their spaces, and takes its ID as a place', () => {
  const book = workbooks.create('Orders', { context: shelfContext }),
    headings = ['Item ', ' Amount', 'Two\nlines']
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [headings, ['a', 1, 2], ['b', 3, 4]] }]))
  done(book.edit([{ edit: 'setTable', range: 'Sheet1!A1:C3', name: 'Orders', totals: { amount: 'sum' } }]))
  const values = (address: string) =>
    done(done(book.range(address)).read()).cells.map((row) => row.map((cell) => ('value' in cell ? cell.value : null)))
  expect(values('Sheet1!A1:C1')).toEqual([headings])
  expect(values('Sheet1!B4')).toEqual([[4]])
  const [, table] = done(book.outline()).outline
  expect(table?.id).toMatch(/^b_/)
  expect(done(book.objects(table?.id ?? '')).objects).toEqual(done(book.objects('Orders')).objects)
})
