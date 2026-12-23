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
const exchange = (book: Book) => value(workbooks.importOffice(value(book.exportOffice()).bytes, 'Explain.xlsx', host()))

it('N05 L05 explains cross-sheet arithmetic for a single inspected cell without changing history [cap:SH-46]', () => {
  const current = workbooks.create('Explain', host())
  const place = 'Sheet1!B2'
  const inspect = (book: Book, target = place) => value(book.objects(target)).objects[0]?.cell
  const explanation = (n: number) => ({
    state: 'complete',
    steps: [
      { operation: 'read', at: 'Inputs!A1', result: n },
      { operation: '*', left: n, right: 3, result: n * 3 },
      { operation: '+', left: n * 3, right: 2, result: n * 3 + 2 },
      { operation: '-', left: n * 3 + 2, right: 1, result: n * 3 + 1 },
    ],
  })
  try {
    value(
      current.edit([
        { edit: 'addSheet', name: 'Inputs' },
        { edit: 'setCells', at: 'Inputs!A1', values: [[4]] },
        { edit: 'setCells', at: place, values: [['=Inputs!A1*3+2-1']] },
      ]),
    )
    const revision = current.revision
    expect(read(current, place)).toEqual([[13]])
    expect(inspect(current)).toHaveProperty('evaluation', explanation(4))
    expect(inspect(current, 'Sheet1!B2:C2')).not.toHaveProperty('evaluation')
    expect(value(value(current.range(place)).read()).cells[0]?.[0]).not.toHaveProperty('evaluation')
    expect(current.revision).toBe(revision)
    value(current.edit([{ edit: 'setCells', at: 'Inputs!A1', values: [[5]] }]))
    expect(inspect(current)).toHaveProperty('evaluation', explanation(5))
    value(current.undo())
    expect(inspect(current)).toHaveProperty('evaluation', explanation(4))
    value(current.redo())
    expect(inspect(current)).toHaveProperty('evaluation', explanation(5))
    const copy = exchange(current)
    try {
      value(copy.edit([{ edit: 'setCells', at: 'Inputs!A1', values: [[7]] }]))
      expect(inspect(copy)).toHaveProperty('evaluation', explanation(7))
      expect(read(copy, place)).toEqual([[22]])
    } finally {
      copy.dispose()
    }
  } finally {
    current.dispose()
  }
})
