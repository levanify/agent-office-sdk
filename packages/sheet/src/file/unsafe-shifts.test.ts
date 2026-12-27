import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { workbooks, type WorkbookEdit } from '../public.ts'
import { madeFile, related, typed, type FileText } from './made-file.ts'

const host = { context: shelfContext }
const rows = '<row r="1"><c r="A1"><v>12</v></c><c r="B1"><v>15</v></c></row>'
const safe = '{01252117-D84E-4E92-8308-4BE1C098FCBB}'
const shifts: readonly WorkbookEdit[] = [
  { edit: 'insertRows', before: 'Data!1', count: 1 },
  { edit: 'deleteRows', rows: 'Data!1:1' },
  { edit: 'moveAxes', range: 'Data!1:1', before: 'Data!3:3' },
  { edit: 'insertColumns', before: 'Data!A', count: 1 },
  { edit: 'deleteColumns', columns: 'Data!A:A' },
  { edit: 'moveAxes', range: 'Data!A:A', before: 'Data!C:C' },
  { edit: 'insertCells', range: 'Data!A1', shift: 'down' },
  { edit: 'insertCells', range: 'Data!A1', shift: 'right' },
  { edit: 'deleteCells', range: 'Data!A1', shift: 'left' },
  { edit: 'deleteCells', range: 'Data!A1', shift: 'up' },
  { edit: 'moveCells', from: 'Data!A1', to: 'Data!C2' },
  { edit: 'moveCells', from: 'Data!B1', to: 'Report!E5' },
  { edit: 'renameSheet', sheet: 'Data', name: 'Facts' },
  { edit: 'deleteSheet', sheet: 'Data' },
]

function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

function open(fixture: FileText) {
  const imported = done(workbooks.importOffice(madeFile(fixture), 'Review.xlsx', host))
  return workbooks.open(done(imported.save()), host)
}

function refusalFor(fixture: FileText) {
  const messages = new Set<string>()
  const book = open(fixture)
  const write: WorkbookEdit = { edit: 'setCells', at: 'Data!D1', values: [[99]] }
  done(book.edit([write]))
  const before = done(book.save()),
    revision = book.revision
  for (const shift of shifts) {
    const tried = book.edit([{ edit: 'setCells', at: 'Data!D1', values: [[7]] }, shift])
    expect(tried).toHaveProperty('refused', 'unsupported')
    if (isRefusal(tried)) messages.add(tried.message)
    expect(book.revision).toBe(revision)
    expect(done(book.save())).toEqual(before)
  }
  expect(messages.size).toBe(1)
  return [...messages][0]
}

function extension(payload: string): FileText {
  return {
    sheets: [
      { name: 'Data', rows },
      { name: 'Report', after: '<extLst>\n' + payload + '\n</extLst>' },
    ],
  }
}

it('S05 refuses structural edits when a worksheet extension has no URI of its own [cap:CMD-SPREADSHEET-INSERT-ROWS]', () => {
  const payload = '<ext><x:watch xmlns:x="urn:watch" ref="Data!A1"/></ext>'
  expect(refusalFor(extension(payload))).toContain('xl/worksheets/sheet2.xml#extLst')
})

it('S05 refuses a shift when only a nested element has a recognized URI [cap:CMD-SPREADSHEET-INSERT-ROWS]', () => {
  const payload = '<ext><x:watch xmlns:x="urn:watch" ref="Data!A1" uri="' + safe + '"/></ext>'
  expect(refusalFor(extension(payload))).toContain('xl/worksheets/sheet2.xml#extLst')
})

it('S05 names unrecognized worksheet extensions and form controls when refusing shifts [cap:CMD-SPREADSHEET-INSERT-ROWS]', () => {
  expect(refusalFor(extension('<ext uri="urn:watch"><x:watch xmlns:x="urn:watch" ref="Data!A1"/></ext>'))).toContain(
    'xl/worksheets/sheet2.xml#urn:watch',
  )
  expect(
    refusalFor({
      sheets: [
        { name: 'Data', rows },
        {
          name: 'Report',
          after: '<controls><control shapeId="1" r:id="p"/></controls>',
          relations:
            '<Relationship Id="p" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp" Target="../ctrlProps/ctrlProp1.xml"/>',
        },
      ],
      parts: {
        'xl/ctrlProps/ctrlProp1.xml':
          '<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" objectType="Drop" fmlaLink="OFFSET(Data!A1,1,0)"/>',
      },
    }),
  ).toContain('xl/ctrlProps/ctrlProp1.xml')
})

it('S05 keeps rows, columns, individual cells and moved cells intact around slicers, pivots and newer charts [cap:CMD-SPREADSHEET-INSERT-ROWS]', () => {
  const data = { name: 'Data', rows },
    report = { name: 'Report' }
  const slicer = 'xl/slicers/slicer1.xml',
    pivot = 'xl/pivotTables/pivotTable1.xml',
    chart = 'xl/charts/chartEx1.xml'
  expect(
    refusalFor({
      sheets: [
        data,
        {
          ...report,
          relations:
            '<Relationship Id="s" Type="http://schemas.microsoft.com/office/2007/relationships/slicer" Target="../slicers/slicer1.xml"/>',
        },
      ],
      parts: { [slicer]: '<slicers xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"/>' },
    }),
  ).toContain(slicer)
  expect(
    refusalFor({
      sheets: [
        data,
        {
          ...report,
          relations:
            '<Relationship Id="p" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/>',
        },
      ],
      parts: {
        [pivot]:
          '<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="Sales" cacheId="1"><location ref="A1:C3" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/></pivotTableDefinition>',
      },
    }),
  ).toContain(pivot)
  const drawing = 'xl/drawings/drawing1.xml'
  expect(
    refusalFor({
      sheets: [
        data,
        { ...report, after: '<drawing r:id="d"/>', relations: related('d', 'drawing', '../drawings/drawing1.xml') },
      ],
      types: typed(drawing, 'drawing'),
      parts: {
        [drawing]: '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>',
        'xl/drawings/_rels/drawing1.xml.rels':
          '<Relationship Id="c" Type="http://schemas.microsoft.com/office/2014/relationships/chartEx" Target="../charts/chartEx1.xml"/>',
        [chart]: '<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"/>',
      },
    }),
  ).toContain(chart)
})

it('S05 still shifts a workbook with a recognized extension and list whitespace [cap:CMD-SPREADSHEET-INSERT-ROWS]', () => {
  const book = open(extension('<ext uri="' + safe + '"/>'))
  done(book.edit([{ edit: 'insertRows', before: 'Data!1', count: 1 }]))
  expect(done(done(book.range('Data!A2')).read()).cells[0]?.[0]).toMatchObject({ value: 12 })
})

it.each(shifts.filter(({ edit }) => edit === 'insertRows' || edit === 'renameSheet' || edit === 'insertColumns'))(
  'S04 allows $edit beside the empty formulas that Excel writes in the cells of a spill',
  (shift) => {
    const spill = `<row r="1"><c r="A1"><v>12</v></c><c r="B1" cm="1"><f t="array" aca="1" ref="B1:B3" ca="1">_xlfn.SEQUENCE(3)</f><v>1</v></c></row><row r="2"><c r="B2"><f ca="1"/><v>2</v></c></row><row r="3"><c r="B3"><f ca="1"></f><v>3</v></c></row>`,
      book = open({ sheets: [{ name: 'Data', rows: spill }] })
    done(book.edit([shift]))
  },
)
