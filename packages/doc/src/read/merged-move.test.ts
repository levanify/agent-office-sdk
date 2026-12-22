import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { child, childrenOf, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents } from '../public.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
it('W03 carries an intact merged block across both axes and refuses split boundaries atomically [cap:DO-29]', () => {
  const host = { context: shelfContext },
    table = 'table 1',
    file = documents.create('Merged', host)
  done(
    file.edit([
      {
        edit: 'addTable',
        where: 'end',
        content: [
          ['Name', 'Sales', 'Costs'],
          ['Group', '', 'Low'],
          ['', '', 'High'],
          ['West', 'Green', 'None'],
        ],
        headingRows: 1,
        totalRow: false,
      },
      { edit: 'mergeTableCells', table, cells: 'A2:B3', merge: true },
    ]),
  )
  const object = (cell: string) => done(file.read({ what: 'object', place: table + ' ' + cell })).objects?.[0]
  const anchor = object('A2')
  if (!anchor) throw Error('Missing merged anchor')
  const before = done(file.save())
  for (const move of [
    { axis: 'row', from: 2, to: 4 },
    { axis: 'column', from: 1, to: 3 },
    { axis: 'row', from: 4, to: 3 },
    { axis: 'column', from: 3, to: 2 },
  ] as const) {
    expect(file.edit([{ edit: 'setTableLayout', table, move }])).toHaveProperty('refused', 'invalid')
    expect(done(file.save())).toEqual(before)
  }
  done(
    file.edit([
      { edit: 'setTableLayout', table, move: { axis: 'row', from: 2, count: 2, to: 3 } },
      { edit: 'setTableLayout', table, move: { axis: 'column', from: 1, count: 2, to: 2 } },
    ]),
  )
  expect(object('B3')).toMatchObject({ id: anchor.id, text: 'Group' })
  const bytes = done(file.exportOffice()).bytes
  const xml = child(child(OfficePackage.open(bytes).xml('word/document.xml'), 'w:body'), 'w:tbl')
  const rows = childrenOf(xml, 'w:tr')
  const property = (row: number) => child(childrenOf(rows[row], 'w:tc')[1], 'w:tcPr')
  expect(child(property(2), 'w:gridSpan')?.attributes['w:val']).toBe('2')
  expect(child(property(2), 'w:vMerge')?.attributes['w:val']).toBe('restart')
  expect(child(property(3), 'w:vMerge')).toBeDefined()
  const reopened = done(documents.importOffice(bytes, 'Merged.docx', host))
  expect(done(reopened.read({ what: 'object', place: table + ' B3' })).objects?.[0]?.text).toBe('Group')
  done(file.undo())
  expect(object('A2')).toEqual(anchor)
})
