import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

const dot = new Uint8Array(
  Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=', 'base64'),
)
let next = 0
const author = {
  context: () => ({
    now: '2026-12-23T09:00:00.000Z',
    author: 'local',
    ids: { next: () => 'local' + ++next },
    linked: () => undefined,
    upload: (id: string) => (id === 'dot' ? dot : undefined),
  }),
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Book = ReturnType<typeof workbooks.create>
const inside = (book: Book) => {
  const [[cell] = []] = done(done(book.range('Sheet1!B2')).read()).cells
  return cell !== undefined && 'picture' in cell ? cell.picture : null
}

it('S28 puts a picture inside a cell, takes it out and puts it back [cap:CMD-SPREADSHEET-ADD-PICTURE]', () => {
  const book = workbooks.create('Products', author)
  book.edit([{ edit: 'addPicture', at: 'Sheet1!B2', upload: 'dot', description: 'A pear', inCell: true }])
  expect(inside(book)).toEqual({ description: 'A pear' })
  done(book.undo())
  expect(inside(book)).toBe(null)
  done(book.redo())
  expect(inside(book)).toEqual({ description: 'A pear' })
  book.dispose()
})
