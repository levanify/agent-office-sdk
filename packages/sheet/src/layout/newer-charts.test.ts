import { readFile } from 'node:fs/promises'
import { beforeAll, expect, it } from 'vitest'
import { loadFonts, type FontBook, type Instruction } from '@office/draw'
import { madeFile, opened, partIn, put, related, written } from '../file/made-file.ts'
import { sheetPages } from './print.ts'

let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url))) })
const names = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"', cx = 'http://schemas.microsoft.com/office/drawing/2014/chartex'
const corner = (name: string, column: number, row: number): string => `<xdr:${name}><xdr:col>${column}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${name}>`
const chart = (kind: string): string => `<cx:chartSpace xmlns:cx="${cx}"><cx:chartData><cx:data id="0"><cx:strDim type="cat"><cx:f>Sheet1!$A$1:$A$3</cx:f><cx:lvl ptCount="3"><cx:pt idx="0">Start</cx:pt><cx:pt idx="1">Change</cx:pt><cx:pt idx="2">Finish</cx:pt></cx:lvl></cx:strDim><cx:numDim type="val"><cx:f>Sheet1!$B$1:$B$3</cx:f><cx:lvl ptCount="3" formatCode="General"><cx:pt idx="0">12</cx:pt><cx:pt idx="1">-5</cx:pt><cx:pt idx="2">7</cx:pt></cx:lvl></cx:numDim></cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="${kind}" uniqueId="{00000000-0000-4000-8000-000000000001}"><cx:dataId val="0"/></cx:series></cx:plotAreaRegion><cx:axis id="0"><cx:catScaling gapWidth="0.5"/><cx:tickLabels/></cx:axis><cx:axis id="1"><cx:valScaling/><cx:tickLabels/></cx:axis></cx:plotArea></cx:chart></cx:chartSpace>`
const file = (kind: string): Uint8Array => madeFile({
  sheets: [{ rows: '<row r="1"><c r="A1"><v>1</v></c></row>', after: '<drawing r:id="d"/>', relations: related('d', 'drawing', '../drawings/drawing1.xml') }],
  parts: {
    'xl/drawings/drawing1.xml': `<xdr:wsDr ${names}><xdr:twoCellAnchor>${corner('from', 1, 1)}${corner('to', 8, 20)}<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Walk"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${cx}"><cx:chart xmlns:cx="${cx}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`,
    'xl/drawings/_rels/drawing1.xml.rels': '<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2014/relationships/chartEx" Target="../charts/chartEx1.xml"/>', 'xl/charts/chartEx1.xml': chart(kind),
  },
  types: '<Override PartName="/xl/charts/chartEx1.xml" ContentType="application/vnd.ms-office.chartex+xml"/>',
})
const wordsIn = (all: readonly Instruction[]): string => all.map((i) => (i.kind === 'group' || i.kind === 'clip' ? wordsIn(i.inside) : i.kind === 'glyphs' ? i.text : '')).join(' ')

it('H14 H08 draws a newer waterfall of a file, says that it shows saved numbers, and keeps its part', () => {
  const book = opened(file('waterfall')), page = sheetPages(book, { fonts }).page(0)
  for (const word of ['Start', 'Change', 'Finish']) expect(wordsIn(page?.instructions ?? [])).toContain(word)
  expect(page?.notExact.join()).toContain('Walk is of a newer kind. It is drawn from the numbers that were saved with it')
  put(book, 'A1', { typed: 2 })
  expect(partIn(written(book).bytes, 'xl/charts/chartEx1.xml')).toContain(chart('waterfall'))
})
it('H14 H08 leaves an empty frame with the reason for the other newer kinds', () => {
  expect(sheetPages(opened(file('treemap')), { fonts }).page(0)?.notExact.join()).toContain('Walk is a chart that is shown as an empty frame, because it is one of the newer kinds that Office 2016 added')
})
