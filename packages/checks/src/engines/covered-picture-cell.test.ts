import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

const logo = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEUlEQVR42mP4z8AARwzIHAA30QP93lYYrgAAAABJRU5ErkJggg==',
  'base64',
)

it('S28 answers a picture for a covered cell with the reason that programs know and says which cell to use [cap:SH-14] [cap:CMD-SPREADSHEET-ADD-PICTURE]', () => {
  const context = { ...shelfContext(), upload: () => new Uint8Array(logo) },
    book = workbooks.create('Products', { context: () => context })
  book.edit([{ edit: 'mergeCells', range: 'Sheet1!B2:C3', how: 'merge' }])
  const before = book.revision,
    answer = book.edit([{ edit: 'addPicture', at: 'Sheet1!C3', upload: 'logo', description: 'Logo', inCell: true }])
  const saysWhere: unknown = expect.stringContaining('Write to Sheet1!B2')
  expect(answer).toMatchObject({ refused: 'exists', message: saysWhere })
  expect(book.revision).toBe(before)
  book.dispose()
})
