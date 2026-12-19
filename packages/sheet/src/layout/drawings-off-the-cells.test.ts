import { readFile } from 'node:fs/promises'
import { loadFonts, type FontBook, type Frame } from '@office/draw'
import { isRefusal, type RawEdit } from '@office/core'
import { beforeAll, describe, expect, it } from 'vitest'
import { opened, partIn, related, typed, written, type FileText } from '../file/made-file.ts'
import { atNine, contextOf, copyOf, done, fromFile, type OpenSheet } from '../changing/on-the-rich-workbook.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { readSheet } from '../read/read-workbook.ts'
import { frameOfDrawing } from './drawings.ts'
import { SheetMetrics } from './sheet-metrics.ts'

const drawing = '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:absoluteAnchor><xdr:pos x="3810000" y="1905000"/><xdr:ext cx="1270000" cy="635000"/><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="Stamp"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>'
const stamped = (): FileText => ({
  sheets: [{ rows: '<row r="1"><c r="A1"><v>1</v></c></row><row r="4"><c r="B4"><v>2</v></c></row>', after: '<drawing r:id="d"/>', relations: related('d', 'drawing', '../drawings/drawing1.xml') }],
  parts: { 'xl/drawings/drawing1.xml': drawing }, types: typed('xl/drawings/drawing1.xml', 'drawing'),
})
const place: Readonly<Frame> = { x: 300, y: 150, width: 100, height: 50 }

describe('drawings that stand on the sheet itself and not on a cell', () => {
  let fonts: FontBook
  beforeAll(async () => { fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url))) })
  const frameIn = (book: WorkbookReader): Frame | undefined => { const [sheet] = book.sheets, found = sheet?.parts.drawings[0]; return sheet === undefined || found === undefined ? undefined : frameOfDrawing(found, new SheetMetrics(book, sheet, fonts)) }
  const inFile = (file: OpenSheet): string => partIn(written(file.reader).bytes, 'xl/drawings/drawing1.xml')
  const asks = (file: OpenSheet, edit: RawEdit, first: string): void => { done(file.request([edit], contextOf('u_1', first), atNine)) }

  it('D10 stands where the file says, also after it was saved and opened again', () => {
    const file = fromFile(stamped())
    for (const book of [file.reader, copyOf(file.reader), opened(written(file.reader).bytes)]) expect(frameIn(book)).toEqual(place)
  })
  it.each<readonly [string, RawEdit]>([
    ['a row is inserted above it', { edit: 'insertRows', before: 'Sheet1!1:1', count: 3 }], ['the first rows go', { edit: 'deleteRows', rows: 'Sheet1!1:2' }], ['a column becomes wider', { edit: 'setColumnWidth', columns: 'Sheet1!A:B', width: 40 }],
    ['it gets another name', { edit: 'placeOnSheet', shape: 'Sheet1!Stamp', name: 'Seal' }],
  ])('D10 S06 stays in its place when %s, here and in the saved file', (_what, edit) => {
    const file = fromFile(stamped())
    asks(file, edit, 'a')
    expect(frameIn(file.reader)).toEqual(place)
    expect(inFile(file)).toContain('<xdr:pos x="3810000" y="1905000"/>')
    expect(frameIn(opened(written(file.reader).bytes))).toEqual(place)
  })
  it('D10 S06 gets another size without losing its place', () => {
    const file = fromFile(stamped())
    asks(file, { edit: 'placeOnSheet', shape: 'Sheet1!Stamp', width: 200 }, 'a')
    for (const book of [file.reader, opened(written(file.reader).bytes)]) expect(frameIn(book)).toEqual({ ...place, width: 200 })
  })
  it('D10 S06 goes with the cells from the place where it is seen when it is asked to', () => {
    const file = fromFile(stamped())
    asks(file, { edit: 'placeOnSheet', shape: 'Sheet1!Stamp', follows: 'place' }, 'a')
    expect(frameIn(file.reader)).toEqual(place)
    asks(file, { edit: 'insertRows', before: 'Sheet1!1:1', count: 2 }, 'b')
    for (const book of [file.reader, opened(written(file.reader).bytes)]) expect(frameIn(book)).toEqual({ ...place, y: 180 })
  })
  it('D10 says the cell that it covers, not the first cell of the sheet', () => {
    const outline = readSheet(fromFile(stamped()).reader, { what: 'outline', place: undefined, after: undefined, limit: 100, role: 'editor' })
    expect(isRefusal(outline) ? outline : JSON.stringify(outline)).toContain('"place":"Sheet1!G11"')
  })
})
