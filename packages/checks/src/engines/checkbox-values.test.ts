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
type Book = ReturnType<typeof workbooks.create>
const answer = (book: Book, edit: Parameters<Book['edit']>[0][number]) => {
  const said = book.edit([edit])
  return isRefusal(said) ? said.refused : 'done'
}

it('S01 writes only the two values of a true or false checkbox when it is asked to check them [cap:CMD-SPREADSHEET-SET-CELLS]', () => {
  const book = workbooks.create('Tasks', author),
    type = (value: string | boolean) =>
      answer(book, { edit: 'setCells', at: 'Sheet1!A1', values: [[value]], validate: true })
  book.edit([
    { edit: 'setInputRule', range: 'Sheet1!A1', rule: { allow: 'checkbox', checked: true, unchecked: false } },
  ])
  expect([
    type(true),
    type('maybe'),
    type(false),
    done(done(book.range('Sheet1!A1')).read()).cells[0]?.[0]?.value,
  ]).toEqual(['done', 'invalid', 'done', false])
  book.dispose()
})
