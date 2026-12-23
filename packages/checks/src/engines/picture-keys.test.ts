import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

const bytesOf = (text: string) => new Uint8Array(Buffer.from(text, 'base64'))
const red = bytesOf(
    'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEUlEQVR42mP4z8AARwzIHAA30QP93lYYrgAAAABJRU5ErkJggg==',
  ),
  black = bytesOf('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=')
function author() {
  let next = 0
  return {
    context: () => ({
      now: '2026-12-23T09:00:00.000Z',
      author: 'local',
      ids: { next: () => 'local' + ++next },
      linked: () => undefined,
      upload: (id: string) => (id === 'red' ? red : id === 'black' ? black : undefined),
    }),
  }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
function catalogue() {
  const book = workbooks.create('Catalogue', author())
  done(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Photo', 'Name'],
          [null, 'Pear'],
          [null, 'Apple'],
          [null, 'Copy'],
        ],
      },
      { edit: 'addPicture', at: 'Sheet1!A2', upload: 'red', description: 'A pear', inCell: true },
      { edit: 'addPicture', at: 'Sheet1!A3', upload: 'black', description: 'An apple', inCell: true },
      { edit: 'copyCells', from: 'Sheet1!A2', to: 'Sheet1!A4' },
    ]),
  )
  return book
}

it('S03 keeps rows with different pictures in their key and removes a copy of the same one [cap:SH-26]', () => {
  const book = catalogue(),
    duplicates = { keys: ['A'], headings: true },
    names = () => done(done(book.range('Sheet1!B2:B4')).read()).cells.map(([cell]) => cell?.value ?? null)
  expect(done(book.objects('Sheet1!A1:B4', { duplicates })).objects).toMatchObject([
    { place: 'Sheet1!4:4', text: 'Sheet1!2:2' },
  ])
  done(book.edit([{ edit: 'deleteRows', rows: 'Sheet1!A1:B4', duplicates }]))
  expect(names()).toEqual(['Pear', 'Apple', null])
  done(book.undo())
  expect(names()).toEqual(['Pear', 'Apple', 'Copy'])
  book.dispose()
})

it('S28 says which formats leave the picture of a cell behind [cap:SH-14]', () => {
  const book = catalogue(),
    says = 'Pictures inside cells were left out. Each such cell holds #VALUE! instead.',
    notesOf = () =>
      [
        book.exportXls(),
        book.exportXlsb(),
        book.exportOds(),
        book.exportDelimited('csv', 'Sheet1'),
        book.exportDelimited('tsv', 'Sheet1'),
      ].map((left) => (done(left).notes ?? []).filter((note) => note === says))
  expect(notesOf()).toEqual([[says], [says], [says], [says], [says]])
  expect(done(book.exportOffice()).notes ?? []).not.toContain(says)
  done(book.edit([{ edit: 'clearCells', range: 'Sheet1!A2:A4' }]))
  expect(notesOf()).toEqual([[], [], [], [], []])
  book.dispose()
})
