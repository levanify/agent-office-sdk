import { isRefusal } from '@office/core'
import { child, childrenOf, everyElement, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents } from '../public.ts'
import { done, host, main } from '../layout/section-widths.cases.ts'

const table = 'table 1'
const key = { column: 2, direction: 'ascending' } as const
const layout = { edit: 'setTableLayout', table } as const
const grid = { edit: 'addTable', where: 'end', headingRows: 1, totalRow: false } as const
function inspect(file: ReturnType<typeof documents.create>, cell: string) {
  const item = done(file.read({ what: 'object', place: table + ' ' + cell })).objects?.[0]
  if (item === undefined) throw Error('Missing ' + cell)
  return item
}
it('W03 sorts mixed decimals stably with secondary keys, keeping row links, totals and heading [cap:CMD-DOCUMENT-SET-TABLE-LAYOUT] [cap:DO-34]', () => {
  const file = documents.create('Mixed rates', host)
  const content = [
    ['Name', 'Value', 'Code'],
    ['East', '1.200,50', '1'],
    ['Delta', '2', '2'],
    ['Zulu', '2,00', '3'],
    ['delta', '2,0', '4'],
    ['None', '', '5'],
    ['Pending', 'TBD', '6'],
    ['North', '-5,5', '7'],
    ['West', '20%', '8'],
    ['Total', '0', '9'],
  ]
  done(
    file.edit([
      { ...grid, totalRow: true, content },
      { edit: 'setHyperlink', at: table + ' A2', to: 'https://example.org/east' },
    ]),
  )
  const initial = done(file.save()),
    retained = inspect(file, 'A2')
  const sort = {
    locale: 'de-DE' as const,
    columns: [key, { column: 1, direction: 'ascending' as const, type: 'text' as const }],
  }
  const order = { ...layout, sort }
  expect(isRefusal(file.edit([order]))).toBe(false)
  const expected = ['Code', '7', '8', '2', '4', '3', '1', '6', '5', '9']
  const codes = (source: typeof file) => expected.map((_, i) => inspect(source, 'C' + (i + 1)).text)
  expect(codes(file)).toEqual(expected)
  expect(inspect(file, 'A7').id).toBe(retained.id)
  const bytes = done(file.exportOffice()).bytes
  const tbl = child(child(OfficePackage.open(bytes).xml(main), 'w:body'), 'w:tbl')
  const rows = childrenOf(tbl, 'w:tr')
  expect(child(child(rows[0], 'w:trPr'), 'w:tblHeader')).toBeDefined()
  const moved = rows[6]
  if (!moved) throw Error('Missing linked row')
  expect([...everyElement(moved)].filter((e) => e.name === 'w:hyperlink').map((e) => textOf(e))).toEqual(['East'])
  expect(codes(done(documents.importOffice(bytes, 'Sorted.docx', host)))).toEqual(expected)
  done(file.undo())
  expect(done(file.save())).toEqual(initial)
  done(file.redo())
  expect(codes(file)).toEqual(expected)
})
it('W03 moves vertical spans as groups and refuses a partial header or invalid second request atomically [cap:DO-34]', () => {
  const file = documents.create('Spans', host)
  done(
    file.edit([
      {
        ...grid,
        content: [
          ['Group', 'Value'],
          ['East', '20'],
          ['', '1'],
          ['West', '4'],
          ['South', '6'],
        ],
      },
      { edit: 'mergeTableCells', table, cells: 'A2:A3', merge: true },
    ]),
  )
  const sort = { columns: [key] },
    order = { ...layout, sort }
  const original = done(file.save())
  for (const bad of [
    { ...layout, sort: { ...sort, header: 2 } },
    { ...layout, sort: { ...sort, header: 0 } },
    { ...layout, sort: { columns: [key, key] } },
    { ...layout, sort: { columns: [{ ...key, column: 3 }] } },
    { ...order, headingRows: 2 },
    { ...order, move: { axis: 'row' as const, from: 2, to: 3 } },
  ]) {
    expect(file.edit([{ edit: 'setText', at: table + ' B4', text: '0' }, bad])).toHaveProperty('refused', 'invalid')
    expect(done(file.save())).toEqual(original)
  }
  expect(isRefusal(file.edit([order]))).toBe(false)
  expect(['B2', 'B3', 'B4', 'B5'].map((place) => inspect(file, place).text)).toEqual(['4', '6', '20', '1'])
  expect(inspect(file, 'A4').documentCell?.rowSpan).toBe(2)
})
