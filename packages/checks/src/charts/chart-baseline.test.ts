import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, openToDraw, plainTheme, type Instruction } from '@office/draw'
import { readXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'

function label(amount: string, mark: string, shift: number) {
  return `<c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>${amount}</a:t></a:r><a:r><a:rPr sz="1400" baseline="${shift}"/><a:t>${mark}</a:t></a:r><a:r><a:rPr sz="1400" baseline="0"/><a:t>m</a:t></a:r></a:p></c:rich></c:tx>`
}
function sizes(list: readonly Instruction[], text: string): readonly number[] {
  return list.flatMap((one): readonly number[] =>
    one.kind === 'group' || one.kind === 'clip'
      ? sizes(one.inside, text)
      : one.kind === 'glyphs' && one.text === text
        ? [one.size]
        : [],
  )
}
async function printChart(shift: number) {
  const xml =
      readXml(`<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart>
  <c:title>${label('Profit', 'A', shift)}</c:title><c:plotArea>
  <c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Sales</c:v></c:tx>
  <c:dLbls><c:dLbl><c:idx val="0"/>${label('42', '2', shift)}<c:dLblPos val="outEnd"/></c:dLbl></c:dLbls>
  <c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>42</c:v></c:pt></c:numLit></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>
  <c:catAx><c:axId val="1"/><c:axPos val="b"/><c:title>${label('Year', 'C', shift)}</c:title><c:crossAx val="2"/></c:catAx>
  <c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>
  </c:plotArea><c:legend><c:legendPos val="r"/><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" baseline="${shift}"/></a:pPr></a:p></c:txPr></c:legend></c:chart></c:chartSpace>`),
    { opened } = openToDraw(xml)
  if (opened.kind === 'kept') throw new Error(opened.why)
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url))),
    drawn = drawChart(opened.chart, { x: 0, y: 0, width: 600, height: 360 }, fonts, plainTheme())
  return { texts: seenIn(drawn.instructions).texts, size: (text: string) => sizes(drawn.instructions, text)[0] }
}
it('H14 keeps raised and lowered marks separate from amounts, titles and the text that follows [cap:TC11]', async () => {
  for (const shift of [30000, -25000]) {
    const { texts, size } = await printChart(shift)
    for (const [amount, mark] of [
      ['Profit', 'A'],
      ['42', '2'],
      ['Year', 'C'],
    ] as const) {
      const i = texts.findIndex((t) => t.text === amount)
      expect(i).toBeGreaterThanOrEqual(0)
      expect(texts[i + 1]?.text).toBe(mark)
      expect((texts[i]?.y ?? 0) - (texts[i + 1]?.y ?? 0)).toBeCloseTo((14 * shift) / 100000)
      expect(size(mark)).toBeCloseTo((14 * 2) / 3)
      expect(texts[i + 2]?.text).toBe('m')
      expect(texts[i + 2]?.y).toBe(texts[i]?.y)
    }
  }
})
it('H14 applies the legend paragraph baseline while leaving an ordinary key full size [cap:TC11]', async () => {
  expect((await printChart(0)).size('Sales')).toBe(14)
  expect((await printChart(30000)).size('Sales')).toBeCloseTo((14 * 2) / 3)
})
