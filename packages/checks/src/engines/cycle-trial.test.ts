import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function host() {
  let next = 0
  return {
    context: () => ({
      now: '2026-12-20T09:00:00.000Z',
      author: 'local',
      ids: { next: () => 'local' + ++next },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Book = ReturnType<typeof workbooks.create>
const cells = (book: Book, at: string) => done(done(book.range('Sheet1!' + at)).read()).cells
it('N10 N12 keeps the accepted iteration report when a bounded seek only tries temporary inputs [cap:SH-45] [cap:SH-61]', () => {
  const book = workbooks.create('Trial', host())
  try {
    done(book.edit([{ edit: 'setCalculation', loops: true, loopCount: 30, loopChange: 0.2 }]))
    done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[2, '=B1/2+A1']] }]))
    const before = cells(book, 'A1:B1')
    expect(before[0]?.[1]).toHaveProperty('iteration', { state: 'converged', rounds: 5, residual: 0.125 })
    const revision = book.revision
    const sought = book.edit([
      {
        edit: 'goalSeek',
        input: 'Sheet1!A1',
        result: 'Sheet1!B1',
        wanted: 999,
        from: 1,
        to: 3,
        close: 1e-5,
        tries: 12,
      },
    ])
    expect(sought).toHaveProperty('refused', 'not_found')
    expect(book.revision).toBe(revision)
    expect(cells(book, 'A1:B1')).toEqual(before)
  } finally {
    book.dispose()
  }
})
