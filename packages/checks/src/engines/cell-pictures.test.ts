import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts } from '@office/draw'
import { unpackFiles } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'

const bytesOf = (text: string) => new Uint8Array(Buffer.from(text, 'base64'))
const red = bytesOf(
    'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEUlEQVR42mP4z8AARwzIHAA30QP93lYYrgAAAABJRU5ErkJggg==',
  ),
  black = bytesOf('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=')
const pictures = new Map([
  ['red', red],
  ['black', black],
])
function author() {
  let next = 0
  return {
    context: () => ({
      now: '2026-12-23T09:00:00.000Z',
      author: 'local',
      ids: { next: () => 'local' + ++next },
      linked: () => undefined,
      upload: (id: string) => pictures.get(id),
    }),
  }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Book = ReturnType<typeof workbooks.create>

const mediaIn = (book: Book) =>
  [...unpackFiles(done(book.exportOffice()).bytes)]
    .filter(([path]) => path.startsWith('xl/media/'))
    .map(([, file]) => file)
const said = (book: Book, at: string) =>
  done(done(book.range(at)).read()).cells.map((row) =>
    row.map((cell) => ('picture' in cell ? cell.picture : (cell.value ?? null))),
  )
const products = () => {
  const book = workbooks.create('Products', author())
  done(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Name', 'Photo'],
          ['Pear', null],
          ['Apple', null],
        ],
      },
      { edit: 'addPicture', at: 'Sheet1!B2', upload: 'red', description: 'A pear', inCell: true },
      { edit: 'addPicture', at: 'Sheet1!B3', upload: 'black', description: 'An apple', inCell: true },
      { edit: 'addPicture', at: 'Sheet1!D2', upload: 'red', description: 'Floating logo', name: 'Logo' },
    ]),
  )
  return book
}
const pear = { description: 'A pear' },
  apple = { description: 'An apple' }

it('S28 sorts, copies, clears and reopens a picture inside a cell while a floating one stays [cap:SH-14]', () => {
  const book = products()
  expect(said(book, 'Sheet1!B2:B3')).toEqual([[pear], [apple]])
  const place = (of: Book) => done(of.outline('Sheet1!Logo')).outline[0]?.place
  expect(place(book)).toBe('Sheet1!D2')
  done(book.edit([{ edit: 'sort', range: 'Sheet1!A1:B3', by: [{ column: 'A' }], headings: true }]))
  const sorted = [
    ['Apple', apple],
    ['Pear', pear],
  ]
  const copy = done(workbooks.importOffice(done(book.exportOffice()).bytes, 'Products.xlsx', author())),
    saved = workbooks.open(done(book.save()), author())
  for (const file of [book, copy, saved]) {
    expect(said(file, 'Sheet1!A2:B3')).toEqual(sorted)
    expect(place(file)).toBe('Sheet1!D2')
    expect(mediaIn(file)).toEqual(expect.arrayContaining([red, black]))
  }
  done(copy.edit([{ edit: 'copyCells', from: 'Sheet1!B3', to: 'Sheet1!B5' }]))
  done(copy.edit([{ edit: 'clearCells', range: 'Sheet1!B2' }]))
  const again = done(workbooks.importOffice(done(copy.exportOffice()).bytes, 'Again.xlsx', author()))
  expect(said(again, 'Sheet1!B2:B5')).toEqual([[null], [pear], [null], [pear]])
  expect(mediaIn(again)).not.toContainEqual(black)
  done(copy.undo())
  expect(said(copy, 'Sheet1!B2')).toEqual([[apple]])
  done(book.undo())
  expect(said(book, 'Sheet1!B2:B3')).toEqual([[pear], [apple]])
  done(book.undo())
  expect(said(book, 'Sheet1!B2:B3')).toEqual([[null], [null]])
  expect(mediaIn(book)).toEqual([])
  done(book.redo())
  expect(said(book, 'Sheet1!B2:B3')).toEqual([[pear], [apple]])
  for (const file of [book, copy, saved, again]) file.dispose()
})

it('S28 refuses a cell picture with a size, a name or a locked cell and gives formulas an error [cap:SH-14]', () => {
  const book = products(),
    picture = { edit: 'addPicture', at: 'Sheet1!C2', upload: 'red', description: '', inCell: true } as const,
    before = book.revision
  for (const more of [{ width: 40 }, { height: 40 }, { name: 'Photo' }, { at: 'Sheet1!C2:C3' }])
    expect(book.edit([{ ...picture, ...more }])).toHaveProperty('refused', 'invalid')
  expect(book.edit([{ ...picture, upload: 'missing' }])).toHaveProperty('refused', 'invalid')
  expect(book.revision).toBe(before)
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!E1', values: [['=B2', '=B2+1', '=COUNTA(B2:B3)']] }]))
  expect(done(done(book.range('Sheet1!E1:G1')).read()).cells).toMatchObject([
    [{ error: '#VALUE!' }, { error: '#VALUE!' }, { value: 2 }],
  ])
  done(book.edit([{ edit: 'protectSheet', sheet: 'Sheet1', on: true }]))
  expect(book.edit([picture])).toHaveProperty('refused', 'not_allowed')
  book.dispose()
})

it('S28 draws the picture inside its cell in proportion [cap:SH-14]', async () => {
  const book = products(),
    fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  const page = done(done(book.range('Sheet1!A1:B3')).pages(fonts)).page(0)
  const drawn = JSON.stringify(page).match(/"kind":"picture"[^}]*"frame":{[^}]*}/g) ?? []
  expect(drawn).toHaveLength(2)
  const [first] = drawn.map((one) => ({
    width: Number(/"width":([0-9.]+)/.exec(one)?.[1]),
    height: Number(/"height":([0-9.]+)/.exec(one)?.[1]),
  }))
  expect((first?.width ?? 0) / (first?.height ?? 1)).toBeCloseTo(2, 1)
  expect(first?.height).toBeLessThanOrEqual(15)
  book.dispose()
})
