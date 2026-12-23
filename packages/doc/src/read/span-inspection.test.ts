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
const merge = { edit: 'mergeTableCells', table, cells: 'A2:B3', merge: true } as const
function report() {
  const file = documents.create('Region', host)
  const create = {
    edit: 'addTable',
    where: 'end',
    content: [
      ['Name', 'Code', 'Flag'],
      ['North', 'Alpha', 'On'],
      ['South', 'Beta', 'Off'],
      ['East', 'Delta', 'On'],
    ],
    headingRows: 1,
    totalRow: false,
  } as const
  done(
    file.edit([{ ...create, content: create.content.map((r) => [...r]) }, { ...create, content: [['Other']] }, merge]),
  )
  return file
}
function object(file: ReturnType<typeof report>, place: string) {
  const item = done(file.read({ what: 'object', place })).objects?.[0]
  if (!item) throw Error('No object at ' + place)
  return item
}
it('W03 reports a rectangular cell span on the original and reopened table [cap:DO-30]', () => {
  const file = report()
  const bytes = done(file.exportOffice()).bytes
  const tbl = child(child(OfficePackage.open(bytes).xml('word/document.xml'), 'w:body'), 'w:tbl')
  const rows = childrenOf(tbl, 'w:tr')
  const props = (r: number) => child(childrenOf(rows[r], 'w:tc')[0], 'w:tcPr')
  expect(child(props(1), 'w:gridSpan')?.attributes['w:val']).toBe('2')
  expect(child(props(1), 'w:vMerge')?.attributes['w:val']).toBe('restart')
  expect(child(props(2), 'w:gridSpan')?.attributes['w:val']).toBe('2')
  expect(child(props(2), 'w:vMerge')).toBeDefined()
  for (const current of [file, done(documents.importOffice(bytes, 'Region.docx', host))]) {
    const anchor = object(current, table + ' A2')
    expect(anchor.text).toEqual('North\nAlpha\nSouth\nBeta')
    expect(object(current, anchor.id)).toMatchObject({
      documentCell: { table: object(current, table).id, anchor: 'A2', rowSpan: 2, columnSpan: 2 },
    })
    expect(object(current, table + ' B2').id).toBe(anchor.id)
    expect(current.read({ what: 'object', place: table + ' A3' })).toHaveProperty('refused', 'invalid')
  }
})
it('W03 splits by retained ID after row insertion and restores the original region [cap:CMD-DOCUMENT-MERGE-TABLE-CELLS] [cap:DO-30]', () => {
  const file = report(),
    anchor = object(file, table + ' A2')
  const split = { ...merge, cells: anchor.id, merge: false }
  done(file.edit([{ edit: 'insertTableRows', table, before: 2, content: [['West', 'Code', 'On']] }]))
  const before = done(file.save())
  expect(isRefusal(file.edit([split]))).toBe(false)
  const at = (name: string) => object(file, table + ' ' + name)
  expect(at('A3')).toMatchObject({
    id: anchor.id,
    text: anchor.text,
    documentCell: { anchor: 'A3', rowSpan: 1, columnSpan: 1 },
  })
  expect(['B3', 'A4', 'B4'].map((name) => at(name).text)).toEqual(['', '', ''])
  expect(new Set(['A3', 'B3', 'A4', 'B4'].map((name) => at(name).id)).size).toBe(4)
  done(file.undo())
  expect(done(file.save())).toEqual(before)
  expect(at('A3')).toMatchObject({ id: anchor.id, documentCell: { anchor: 'A3', rowSpan: 2, columnSpan: 2 } })
  const remove = { ...split, cells: object(file, 'table 2 A1').id }
  for (const change of [remove, { ...merge, cells: 'B3:C4' }, { ...split, cells: at('C3').id }]) {
    expect(file.edit([{ edit: 'setText', at: 'table 1 C3 paragraph 1', text: 'wrong' }, change])).toHaveProperty(
      'refused',
      'invalid',
    )
    expect(done(file.save())).toEqual(before)
  }
  done(file.redo())
  expect(at('B4').text).toBe('')
})
