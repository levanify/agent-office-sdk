import { isRefusal, type Refusal } from '@office/core'
import { bytesOfText, OfficePackage, textOfBytes, unpackFiles } from '@office/ooxml'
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
type Book = ReturnType<typeof workbooks.create>
const picturesIn = (book: Book, at: string) =>
  done(done(book.range(at)).read()).cells.map(([cell]) => cell?.picture?.description ?? cell?.value ?? null)
const mediaIn = (bytes: Uint8Array) =>
  [...unpackFiles(bytes)].filter(([path]) => path.startsWith('xl/media/')).map(([, file]) => file)

const richData = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata'
function asExcelWritesIt(bytes: Uint8Array): Uint8Array {
  const file = OfficePackage.open(bytes),
    write = (path: string, text: string) => {
      expect(file.has(path)).toBe(true)
      file.setBytes(path, bytesOfText(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${text}`))
    }
  write(
    'xl/richData/rdrichvaluestructure.xml',
    `<rvStructures xmlns="${richData}" count="1"><s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/></s></rvStructures>`,
  )
  write(
    'xl/richData/rdrichvalue.xml',
    `<rvData xmlns="${richData}" count="2"><rv s="0"><v>0</v><v>5</v></rv><rv s="0"><v>1</v><v>5</v></rv></rvData>`,
  )
  return file.save(1)
}

it('S28 opens the cell pictures of Excel, keeps them beside an edit and drops one that was cleared [cap:SH-14]', () => {
  const book = workbooks.create('Products', author())
  done(
    book.edit([
      { edit: 'addPicture', at: 'Sheet1!B1', upload: 'red', description: '', inCell: true },
      { edit: 'addPicture', at: 'Sheet1!B2', upload: 'black', description: '', inCell: true },
      { edit: 'setCells', at: 'Sheet1!B3', values: [['=1/0'], ['=LAMBDA(x,x)']] },
    ]),
  )
  const excel = asExcelWritesIt(done(book.exportOffice()).bytes),
    opened = done(workbooks.importOffice(excel, 'Products.xlsx', author()))
  expect(picturesIn(opened, 'Sheet1!B1:B2')).toEqual(['', ''])
  done(opened.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['Pear']] }]))
  const beside = done(opened.exportOffice()).bytes,
    marks = (bytes: Uint8Array) =>
      [
        ...textOfBytes(unpackFiles(bytes).get('xl/worksheets/sheet1.xml') ?? new Uint8Array()).matchAll(
          /<c r="B[12]"[^>]*>/g,
        ),
      ].map(([cell]) => /vm="([0-9]+)"/.exec(cell)?.[1])
  expect(marks(beside)).toEqual(marks(excel))
  expect(mediaIn(beside)).toEqual(expect.arrayContaining([red, black]))
  done(opened.edit([{ edit: 'copyCells', from: 'Sheet1!B2', to: 'Sheet1!B5' }]))
  done(opened.edit([{ edit: 'clearCells', range: 'Sheet1!B1' }]))
  const cleared = done(opened.exportOffice()).bytes,
    again = done(workbooks.importOffice(cleared, 'Again.xlsx', author()))
  expect(picturesIn(again, 'Sheet1!B1:B2')).toEqual([null, ''])
  expect(picturesIn(again, 'Sheet1!B5')).toEqual([''])
  expect(mediaIn(cleared)).toContainEqual(black)
  expect(mediaIn(cleared)).not.toContainEqual(red)
  for (const copy of ['clean', 'numbers'] as const) {
    const shared = done(opened.exportOffice(copy)).bytes,
      reopened = done(workbooks.importOffice(shared, 'Shared.xlsx', author()))
    expect(picturesIn(reopened, 'Sheet1!B1:B2')).toEqual([null, ''])
    expect(mediaIn(shared)).toHaveLength(1)
    reopened.dispose()
  }
  for (const item of [book, opened, again]) item.dispose()
})
