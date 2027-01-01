import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { Schema } from 'effect'

function author() {
  let next = 0
  return {
    context: () => ({
      now: '2026-12-23T09:00:00.000Z',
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

const look = (book: Book, at: string) =>
  Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(
    JSON.parse(done(book.objects(`Sheet1!@formats:${at}`)).objects[0]?.text ?? '{}'),
  )

it('S07 reads alignment, wrapping and text direction back in the words that set them [cap:SH-11] [cap:SH-13]', () => {
  const book = workbooks.create('Headings', author())
  done(
    book.edit([
      { edit: 'setCells', at: 'Sheet1!A1', values: [['Narrow', 'Stacked', 'Plain']] },
      {
        edit: 'setStyle',
        range: 'Sheet1!A1',
        alignment: { across: 'centreAcross', down: 'middle', wrap: true, indent: 2, turn: 135 },
      },
      { edit: 'setStyle', range: 'Sheet1!B1', alignment: { turn: 255, shrink: true } },
    ]),
  )
  const plain = { across: 'general', down: 'bottom', wrap: false, shrink: false, indent: 0, turn: 0 },
    expected = [
      { ...plain, across: 'centreAcross', down: 'middle', wrap: true, indent: 2, turn: 135 },
      { ...plain, turn: 255, shrink: true },
      plain,
    ]
  const copy = done(workbooks.importOffice(done(book.exportOffice()).bytes, 'Headings.xlsx', author()))
  for (const file of [book, copy])
    for (const [i, cell] of ['A1', 'B1', 'C1'].entries())
      expect(look(file, cell)).toHaveProperty('alignment', expected[i])
  done(book.undo())
  expect(look(book, 'A1')).toHaveProperty('alignment', plain)
  copy.dispose()
  book.dispose()
})
