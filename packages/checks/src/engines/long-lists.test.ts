import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

let next = 0
const author = {
  context: () => ({
    now: '2026-12-23T09:00:00.000Z',
    author: 'local',
    ids: { next: () => 'local' + ++next },
    linked: () => undefined,
    upload: () => undefined,
  }),
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

it('S03 removes 50,000 scattered duplicates from a list of 100,000 rows, and undoes and repeats it [cap:SH-26]', () => {
  const book = workbooks.create('Orders', author),
    count = 100_000,
    rows = `Sheet1!A1:B${count + 1}`,
    values = Array.from({ length: count }, (_, i) => [`Order ${i >> 1}`, i]),
    read = (at: string) => done(done(book.range(at)).read()).cells.map((row) => row.map((cell) => cell.value ?? null))
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['Order', 'Line'], ...values] }]))
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!D1', values: [[`=SUM(B2:B${count + 1})`]] }]))
  const all = [[4_999_950_000]],
    left = [[2_499_950_000]]
  expect(read('Sheet1!D1')).toEqual(all)
  done(book.edit([{ edit: 'deleteRows', rows, duplicates: { keys: ['A'] } }]))
  const shorter = [
    ['Order 49999', 99_998],
    [null, null],
  ]
  expect(read('Sheet1!A50001:B50002')).toEqual(shorter)
  expect(read('Sheet1!D1')).toEqual(left)
  done(book.undo())
  expect(read('Sheet1!A50001:B50002')).toEqual([
    ['Order 24999', 49_999],
    ['Order 25000', 50_000],
  ])
  expect(read('Sheet1!D1')).toEqual(all)
  done(book.redo())
  expect(read('Sheet1!A50001:B50002')).toEqual(shorter)
  expect(read('Sheet1!D1')).toEqual(left)
  book.dispose()
}, 60_000)
