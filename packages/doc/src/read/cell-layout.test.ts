import { child, childrenOf, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents, openSnapshot, read, documentPages } from '../public.ts'
import { done, fonts, host, main } from '../layout/section-widths.cases.ts'

const table = 'table 1'
const border = { width: 2, colour: '#325784' }
const style = {
  vertical: 'middle',
  paragraph: { align: 'right' },
  fill: '#DDEEFF',
  borders: { right: border },
} as const
function object(file: ReturnType<typeof documents.create>, name: string) {
  return done(file.read({ what: 'object', place: table + ' ' + name })).objects?.[0]
}
it('W03 inspects resized merged widths and the same styled edge from both sides after DOCX reopen [cap:DO-31]', () => {
  const file = documents.create('Style', host)
  done(
    file.edit([
      {
        edit: 'addTable',
        where: 'end',
        headingRows: 1,
        totalRow: false,
        columnWidths: [90, 100, 110],
        content: [
          ['One', 'Two', 'Three'],
          ['North', '', 'Sales'],
        ],
      },
      { edit: 'mergeTableCells', table, cells: 'A2:B2', merge: true },
      { edit: 'setTableLayout', table, columnWidths: [null, 120] },
      { edit: 'setTableCells', table, cells: 'A2', style },
    ]),
  )
  const bytes = done(file.exportOffice()).bytes
  const tbl = child(child(OfficePackage.open(bytes).xml(main), 'w:body'), 'w:tbl')
  const props = childrenOf(childrenOf(tbl, 'w:tr')[1], 'w:tc').map((c) => child(c, 'w:tcPr'))
  expect(child(props[0], 'w:tcW')?.attributes['w:w']).toBe('4200')
  for (const edge of [
    child(child(props[0], 'w:tcBorders'), 'w:right'),
    child(child(props[1], 'w:tcBorders'), 'w:left'),
  ]) {
    expect(edge?.attributes).toMatchObject({ 'w:sz': '16', 'w:color': '325784' })
  }
  for (const current of [file, done(documents.importOffice(bytes, 'Style.docx', host))]) {
    expect(object(current, 'A2')).toMatchObject({
      documentCell: {
        format: {
          width: 210,
          columnWidths: [90, 120],
          vertical: 'middle',
          alignment: 'right',
          fill: '#DDEEFF',
          borders: { right: border },
        },
      },
    })
    expect(object(current, 'C2')).toMatchObject({ documentCell: { format: { width: 110, borders: { left: border } } } })
    const doc = openSnapshot(done(current.save()))
    const ask = {
      what: 'object',
      place: 'table 1 A2',
      role: 'editor',
      after: undefined,
      limit: 1,
      historyDisplay: '2026-12-19',
    } as const
    const first = object(current, 'A2')
    expect(done(read(doc, ask)).objects).toEqual([
      { kind: 'table cell', id: first?.id, text: first?.text, place: first?.place },
    ])
  }
  const before = done(file.save())
  expect(
    file.edit([
      { edit: 'setTableCells', table, cells: 'A2', style: { vertical: 'bottom' } },
      { edit: 'setTableLayout', table, columnWidths: [1200] },
    ]),
  ).toHaveProperty('refused', 'invalid')
  expect(done(file.save())).toEqual(before)
})
it('W03 keeps the same entry across two pages, repeats the header and switches to whole rows [cap:DO-32]', () => {
  const file = documents.create('Continued', host)
  const narrow = { spaceBefore: 0, spaceAfter: 0, lineSpacing: { points: 16 } }
  const cell = (text: string) => ({ text, paragraph: narrow })
  done(
    file.edit([
      {
        edit: 'setSection',
        section: 'all',
        paper: { width: 270, height: 160 },
        margins: { left: 20, right: 20, top: 20, bottom: 20 },
      },
      {
        edit: 'addTable',
        where: 'end',
        headingRows: 1,
        totalRow: false,
        columnWidths: [180],
        content: [[cell('Label')], [cell('North')], [cell('A\vB\vC\vD')]],
      },
      { edit: 'setTableLayout', table, rowHeights: [24, 54], rowsMayBreak: true },
    ]),
  )
  const pages = (source: typeof file) => {
    const laid = documentPages(openSnapshot(done(source.save())), fonts)
    const cell = (address: string) =>
      Array.from({ length: laid.count }, (_, i) =>
        laid
          .cellsOn(i)
          .filter((c) => c.cell === object(source, address)?.id)
          .map((c) => [i + 1, c.repeated]),
      ).flat()
    expect(cell('A1')).toEqual([
      [1, false],
      [2, true],
    ])
    return cell('A3')
  }
  expect(pages(file)).toEqual([
    [1, false],
    [2, false],
  ])
  expect(object(file, 'A3')).toMatchObject({ documentCell: { flow: { headingRows: 1, rowsMayBreak: true } } })
  const initial = object(file, 'A3')
  done(file.edit([{ edit: 'setTableLayout', table, rowsMayBreak: false }]))
  expect(pages(file)).toEqual([[2, false]])
  expect(object(file, 'A3')).toMatchObject({
    id: initial?.id,
    text: initial?.text,
    documentCell: { flow: { headingRows: 1, rowsMayBreak: false } },
  })
  const bytes = done(file.exportOffice()).bytes
  const xml = child(child(OfficePackage.open(bytes).xml(main), 'w:body'), 'w:tbl')
  const rows = childrenOf(xml, 'w:tr')
  expect(child(child(rows[0], 'w:trPr'), 'w:tblHeader')).toBeDefined()
  expect(child(child(rows[2], 'w:trPr'), 'w:cantSplit')).toBeDefined()
  expect(pages(done(documents.importOffice(bytes, 'Continued.docx', host)))).toEqual([[2, false]])
  done(file.undo())
  expect(pages(file)).toEqual([
    [1, false],
    [2, false],
  ])
  expect(object(file, 'A3')).toEqual(initial)
})
