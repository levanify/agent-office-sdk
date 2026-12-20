import { isRefusal, type Refusal } from '@office/core'
import { attribute, canonicalXml, childrenOf, readXml, textOf, unpackFiles } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function host() {
  let next = 0
  return { context: () => ({ now: '2026-12-20T09:00:00.000Z', author: 'local', ids: { next: () => 'local' + ++next }, linked: () => undefined, upload: () => undefined }) }
}
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
type Book = ReturnType<typeof workbooks.create>
const bytes = (book: Book) => done(book.exportOffice()).bytes
const opened = (file: Uint8Array) => done(workbooks.importOffice(file, 'Arrays.xlsx', host()))
const values = (book: Book, place: string) => done(done(book.range(place)).read()).cells.map((row) => row.map((c) => c.error ?? c.value ?? null))
function blocked() {
  const book = workbooks.create('Blocked', host())
  done(book.edit([
    { edit: 'setCells', at: 'Sheet1!A1', values: [['=SEQUENCE(3)', '=SUM(A1#)', '="x"+1'], [null], [99]] },
    { edit: 'setCells', at: 'Sheet1!E1', values: [['=SEQUENCE(2,3)'], [null, null, 8]] },
  ]))
  return book
}
function records(file: Uint8Array) {
  const parts = unpackFiles(file)
  const part = (name: string) => readXml(canonicalXml(new TextDecoder().decode(parts.get('xl/richData/' + name + '.xml'))))
  expect(parts.has('xl/richData/rdrichvalue.xml')).toBe(true)
  const structures = childrenOf(part('rdrichvaluestructure'), 'xlrd:s')
  return childrenOf(part('rdrichvalue'), 'xlrd:rv').map((rv) => {
    const structure = structures[Number(attribute(rv, 's'))], keys = childrenOf(structure, 'xlrd:k')
    expect(attribute(structure, 't')).toBe('_error')
    return Object.fromEntries(childrenOf(rv, 'xlrd:v').map((v, i): [string, number] => [attribute(keys[i], 'n') ?? '', Number(textOf(v))]))
  })
}
it('N12 F02 reopens a blocked array without changing its error and restores the spill after clearing the obstruction [cap:XLSX-SPILL-ERROR]', () => {
  const book = blocked()
  const expected = [['#SPILL!', '#REF!', '#VALUE!'], [null, null, null], [99, null, null]]
  expect(values(book, 'Sheet1!A1:C3')).toEqual(expected)
  const copy = opened(bytes(book))
  expect(values(copy, 'Sheet1!A1:C3')).toEqual(expected)
  expect(values(copy, 'Sheet1!E1')).toEqual([['#SPILL!']])
  done(copy.edit([{ edit: 'setCells', at: 'Sheet1!A3', values: [[null]] }]))
  expect(values(copy, 'Sheet1!A1:B3')).toEqual([[1, 6], [2, null], [3, null]])
  done(copy.undo())
  expect(values(copy, 'Sheet1!A1:C3')).toEqual(expected)
  done(copy.redo())
  expect(values(copy, 'Sheet1!A1:B3')).toEqual([[1, 6], [2, null], [3, null]])
  copy.dispose()
  book.dispose()
})
it('N12 F02 writes horizontal and vertical offsets for blocked arrays and shares identical rich errors across sheets on another save [cap:XLSX-SPILL-ERROR]', () => {
  const book = blocked(), file = bytes(book)
  const first = [{ errorType: 8, colOffset: 0, rwOffset: 2 }, { errorType: 8, colOffset: 2, rwOffset: 1 }]
  expect(records(file)).toEqual(first)
  const copy = opened(file)
  done(copy.edit([{ edit: 'addSheet', name: 'Next' }]))
  done(copy.edit([{ edit: 'setCells', at: 'Next!A1', values: [['=SEQUENCE(3)', '=SEQUENCE(1,4)', 1], [10]] }]))
  const again = bytes(copy)
  expect(records(again)).toEqual([...first, { errorType: 8, colOffset: 3, rwOffset: 0 }])
  const back = opened(again)
  expect(values(back, 'Sheet1!E1')).toEqual([['#SPILL!']])
  expect(values(back, 'Next!A1:C1')).toEqual([['#SPILL!', '#SPILL!', 1]])
  for (const each of [book, copy, back]) each.dispose()
})
it('N12 F02 updates a blocked extent when only the row count changes and keeps the other cell intact [cap:XLSX-SPILL-ERROR]', () => {
  const book = workbooks.create('Resizing', host())
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['=SEQUENCE(C1)', '=SEQUENCE(3)', 3], [1, 2]] }]))
  const copy = opened(bytes(book))
  done(copy.edit([{ edit: 'setCells', at: 'Sheet1!C1', values: [[6]] }]))
  const output = bytes(copy)
  const xml = new TextDecoder().decode(unpackFiles(output).get('xl/worksheets/sheet1.xml'))
  const all = records(output)
  const dimensions = (ref: string) => all[Number(new RegExp('<c r="' + ref + '"[^>]* vm="([0-9]+)"').exec(xml)?.[1]) - 1]
  expect(dimensions('A1')).toEqual({ errorType: 8, colOffset: 0, rwOffset: 5 })
  expect(dimensions('B1')).toEqual({ errorType: 8, colOffset: 0, rwOffset: 2 })
  book.dispose()
  copy.dispose()
})
