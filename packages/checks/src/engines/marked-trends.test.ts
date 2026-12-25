import { readFile } from 'node:fs/promises'
import { loadFonts } from '@office/draw'
import { fontFolder } from '../access/office-with-real-files.ts'
import { isRefusal, type Refusal } from '@office/core'
import { unpackFiles } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function author() {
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
const exported = (session: Book) => done(session.exportOffice()).bytes
const part = (session: Book, path = 'xl/worksheets/sheet1.xml') =>
  new TextDecoder().decode(unpackFiles(exported(session)).get(path))
const reopened = (book: Book) => done(workbooks.importOffice(exported(book), 'Operations.xlsx', author()))

it('S28 draws a trend with its own limits, line width, direction and marked points, and keeps them in the file [cap:SH-59]', async () => {
  const book = workbooks.create('Trends', author()),
    fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  const paint = (session: Book): string =>
    JSON.stringify(done(done(session.range('Sheet1!E2')).pages(fonts)).page(0)).toLowerCase()
  const base = { edit: 'setSparkline', target: 'Sheet1!E2', source: 'Sheet1!A2:D2', colour: '#157A86' } as const
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A2', values: [[3, -2, 7, 5]] }, base]))
  const plain = paint(book)
  for (const more of [
    { least: -10, most: 10 },
    { width: 2 },
    { backwards: true },
    { marks: { first: '#1F8A3B', last: '#7B3FA0', highest: '#AA0000', lowest: '#0000AA', negative: '#CC5500' } },
  ]) {
    done(book.edit([{ ...base, ...more }]))
    expect(paint(book)).not.toEqual(plain)
    expect(paint(reopened(book))).toEqual(paint(book))
  }
  const xml = part(book)
  for (const said of ['first="1"', 'last="1"', 'high="1"', 'low="1"', 'negative="1"']) expect(xml).toContain(said)
  for (const colour of ['1f8a3b', 'aa0000', '0000aa']) expect(paint(book)).toContain(colour)
  done(book.edit([{ ...base, kind: 'column', marks: { first: '#1F8A3B', last: '#7B3FA0' }, backwards: true }]))
  for (const colour of ['1f8a3b', '7b3fa0', '157a86']) expect(paint(book)).toContain(colour)
  done(book.edit([{ ...base, least: 0, most: 100, width: 2, backwards: true }]))
  expect(part(book)).toContain('lineWeight="2"')
  expect(done(book.objects('Sheet1!E2')).objects[0]?.cell?.sparkline).toMatchObject({
    least: 0,
    most: 100,
    width: 2,
    backwards: true,
  })
  expect(book.edit([{ ...base, least: 5, most: 1 }])).toHaveProperty('refused', 'invalid')
  expect(book.edit([{ ...base, shared: true, least: 1 }])).toHaveProperty('refused', 'invalid')
  book.dispose()
})
