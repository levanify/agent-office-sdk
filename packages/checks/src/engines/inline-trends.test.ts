import { readFile } from 'node:fs/promises'
import { loadFonts } from '@office/draw'
import { fontFolder } from '../access/office-with-real-files.ts'
import { isRefusal, type Refusal } from '@office/core'
import { unpackFiles } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function author() {
  let next = 0
  return { context: () => ({ now: '2026-12-20T09:00:00.000Z', author: 'local', ids: { next: () => 'local' + ++next }, linked: () => undefined, upload: () => undefined }) }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Book = ReturnType<typeof workbooks.create>
const exported = (session: Book) => done(session.exportOffice()).bytes
const part = (session: Book, path = 'xl/worksheets/sheet1.xml') => new TextDecoder().decode(unpackFiles(exported(session)).get(path))
const reopened = (book: Book) => done(workbooks.importOffice(exported(book), 'Operations.xlsx', author()))

it('S28 binds inline trends to live cells, shares scale and exports line, column and win-loss groups', async () => {
  const book = workbooks.create('Trends', author()), target = 'Sheet1!E2:E3', source = 'Sheet1!A2:D3'
  const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  const paint = (session: Book, at = 'Sheet1!E2') => JSON.stringify(done(done(session.range(at)).pages(fonts)).page(0)).toLowerCase()
  const change = { edit: 'setSparkline', target, source, colour: '#CC4477', axis: true, shared: true } as const
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A2', values: [[-5, null, 10, 8], [3, 2, -8, 25]] }]))
  const plain = paint(book)
  done(book.edit([{ ...change, kind: 'line', empty: 'gap' }]))
  const gap = paint(book)
  expect(gap).not.toEqual(plain)
  expect(gap).toContain('cc4477')
  expect(done(book.objects(target)).objects.map((o) => o.cell?.sparkline)).toMatchObject([
    { kind: 'line', source: 'Sheet1!A2:D2', shared: true, empty: 'gap' },
    { kind: 'line', source: 'Sheet1!A3:D3', shared: true, empty: 'gap' },
  ])
  const xml = part(book)
  expect(xml).toContain('minAxisType="group"')
  expect(xml).toContain('maxAxisType="group"')
  expect(xml).toContain('Sheet1!A2:D2')
  expect(xml).toContain('Sheet1!A3:D3')
  const copy = reopened(book)
  expect(paint(copy)).toEqual(gap)
  done(copy.edit([{ edit: 'setCells', at: 'Sheet1!D3', values: [[100]] }]))
  expect(paint(copy)).not.toEqual(gap)
  done(copy.undo())
  expect(paint(copy)).toEqual(gap)
  done(copy.edit([{ ...change, kind: 'line', empty: 'span' }]))
  expect(paint(copy)).not.toEqual(gap)
  expect(part(copy)).toContain('displayEmptyCellsAs="span"')
  done(copy.edit([{ ...change, kind: 'column', empty: 'zero' }]))
  const bars = paint(copy)
  expect(bars).not.toEqual(gap)
  expect(part(copy)).toContain('type="column"')
  done(copy.edit([{ ...change, kind: 'winLoss' }]))
  expect(paint(copy)).not.toEqual(bars)
  expect(part(copy)).toContain('type="stacked"')
  done(copy.edit([{ edit: 'setSparkline', target, source: null }]))
  expect(part(copy)).not.toContain('x14:sparklineGroups')
  done(copy.undo())
  expect(part(copy)).toContain('type="stacked"')
  for (const wrong of ['Sheet1!A2:D4', 'Sheet1!A2:E3', 'Gone!A2:D3']) expect(book.edit([{ ...change, source: wrong }])).toHaveProperty('refused', 'invalid')
  for (const file of [book, copy]) file.dispose()
})
