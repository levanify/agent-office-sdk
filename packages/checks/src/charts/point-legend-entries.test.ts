import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, openToDraw, plainTheme } from '@office/draw'
import { readXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'

const labels = ['Cash', 'Loan', 'Equity']
const style = '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr b="1"/></a:pPr></a:p></c:txPr>'
const entry = (index: number, content: string) => `<c:legendEntry><c:idx val="${index}"/>${content}</c:legendEntry>`
async function keys(kind: string, entries: string, side = 'b') {
  const bar = kind === 'barChart',
    axes =
      '<c:catAx><c:axId val="1"/><c:delete val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:delete val="1"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>',
    xml =
      readXml(`<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart>
    <c:plotArea><c:${kind}>${bar ? '<c:barDir val="col"/><c:grouping val="clustered"/>' : ''}<c:varyColors val="1"/>
    <c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strLit><c:ptCount val="3"/>${labels.map((label, i) => `<c:pt idx="${i}"><c:v>${label}</c:v></c:pt>`).join('')}</c:strLit></c:cat>
    <c:val><c:numLit><c:ptCount val="3"/><c:pt idx="0"><c:v>12</c:v></c:pt><c:pt idx="1"><c:v>48</c:v></c:pt><c:pt idx="2"><c:v>40</c:v></c:pt></c:numLit></c:val></c:ser>
    ${bar ? '<c:axId val="1"/><c:axId val="2"/>' : ''}</c:${kind}>${bar ? axes : ''}</c:plotArea>
    <c:legend><c:legendPos val="${side}"/>${entries}</c:legend></c:chart></c:chartSpace>`),
    { opened } = openToDraw(xml)
  if (opened.kind === 'kept') throw new Error(opened.why)
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url))),
    drawn = drawChart(opened.chart, { x: 0, y: 0, width: 480, height: 288 }, fonts, plainTheme())
  return seenIn(drawn.instructions)
    .texts.map((t) => t.text)
    .filter((v) => labels.includes(v))
}
const kinds = ['pieChart', 'doughnutChart', 'barChart']
it('H14 keeps the name of a point when its legend entry does not delete it [cap:TC12]', async () => {
  for (const kind of kinds) {
    expect(await keys(kind, '')).toEqual(labels)
    expect(await keys(kind, entry(1, ''))).toEqual(labels)
    expect(await keys(kind, entry(1, style), 'r')).toEqual(labels)
    for (const val of ['false', '0']) expect(await keys(kind, entry(1, `<c:delete val="${val}"/>`))).toEqual(labels)
  }
})
it('H14 leaves out only the deleted name when another legend entry has formatting [cap:TC12]', async () => {
  for (const kind of kinds) {
    for (const val of ['true', '1']) {
      expect(await keys(kind, entry(0, style) + entry(1, `<c:delete val="${val}"/>`), 'r')).toEqual(['Cash', 'Equity'])
    }
  }
})
