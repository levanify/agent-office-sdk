import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { child, childrenOf, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents } from '../public.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
const host = { context: shelfContext },
  table = 'table 1'
function report() {
  const file = documents.create('Items', host)
  done(
    file.edit([
      {
        edit: 'addTable',
        where: 'end',
        content: [
          ['Name', 'Sales', 'Costs'],
          ['North', 'Red', 'Low'],
          ['South', 'Blue', 'High'],
          ['West', 'Green', 'None'],
        ],
        headingRows: 1,
        totalRow: false,
      },
      { edit: 'setTableLayout', table, columnWidths: [100, 120, 80] },
    ]),
  )
  return file
}
function cell(file: ReturnType<typeof report>, name: string) {
  const item = done(file.read({ what: 'object', place: table + ' ' + name })).objects?.[0]
  if (item === undefined) throw Error('Missing cell ' + name)
  return { id: item.id, text: item.text }
}
it('W03 retains a cell through a row move, column insertion, column move and undo [cap:DO-29]', () => {
  const file = report()
  const blue = cell(file, 'B3')
  expect(blue.text).toBe('Blue')
  const first = { move: { axis: 'row', from: 3, to: 2 } } as const
  const result = file.edit([{ edit: 'setTableLayout', table, ...first }])
  expect(isRefusal(result)).toBe(false)
  expect(cell(file, 'B2')).toEqual(blue)
  done(file.edit([{ edit: 'insertTableColumns', table, before: 2, content: [['Code'], ['S'], ['N'], ['W']] }]))
  expect(cell(file, 'C2')).toEqual(blue)
  const base = file.revision
  const left = { move: { axis: 'column', from: 3, to: 1 } } as const
  done(file.edit([{ edit: 'setTableLayout', table, ...left }]))
  expect(cell(file, 'A2')).toEqual(blue)
  expect(file.editAt(base, [{ edit: 'setTableLayout', table, ...first }])).toHaveProperty('refused', 'changed_since')
  done(file.undo())
  expect(cell(file, 'C2')).toEqual(blue)
  done(file.redo())
  expect(cell(file, 'A2')).toEqual(blue)
  const bytes = done(file.exportOffice()).bytes
  const xml = child(child(OfficePackage.open(bytes).xml('word/document.xml'), 'w:body'), 'w:tbl')
  expect(childrenOf(child(xml, 'w:tblGrid'), 'w:gridCol').map((g) => g.attributes['w:w'])).toEqual([
    '2400',
    '2000',
    '2000',
    '1600',
  ])
  expect(childrenOf(xml, 'w:tr').map((row) => child(child(row, 'w:trPr'), 'w:tblHeader') !== undefined)).toEqual([
    true,
    false,
    false,
    false,
  ])
  const copy = done(documents.importOffice(bytes, 'Rows.docx', host))
  expect(['A2', 'B2', 'C2', 'D2'].map((name) => cell(copy, name).text)).toEqual(['Blue', 'South', 'S', 'High'])
})
