import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, openToDraw, plainTheme } from '@office/draw'
import { readXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'

const numbers = (name: string, values: readonly number[]) =>
  `<c:${name}><c:numLit><c:ptCount val="3"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numLit></c:${name}>`
const labels = '<c:dLbls><c:showVal val="1"/></c:dLbls>'
const colour = (hex: string) =>
  `<c:spPr><a:solidFill><a:srgbClr val="${hex}"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="${hex}"/></a:solidFill></a:ln></c:spPr>`
const series = (at: number, name: string, hex: string, marker: string, data: string) =>
  `<c:ser><c:idx val="${at}"/><c:order val="${at}"/><c:tx><c:v>${name}</c:v></c:tx>${colour(hex)}${marker}${labels}${data}</c:ser>`
const kinds = [
  ['barChart', 'clustered'],
  ['barChart', 'stacked'],
  ['barChart', 'percentStacked'],
  ['lineChart', 'standard'],
  ['lineChart', 'stacked'],
  ['areaChart', 'standard'],
  ['areaChart', 'stacked'],
  ['scatterChart', undefined],
] as const
function chart([kind, grouping]: (typeof kinds)[number], blanks: string) {
  const dots = kind === 'scatterChart',
    marker = dots || kind === 'lineChart' ? '<c:marker><c:symbol val="none"/></c:marker>' : '',
    x = dots ? numbers('xVal', [1, 2, 3]) : '',
    both =
      series(0, 'Sales', '116699', marker, x + numbers(dots ? 'yVal' : 'val', [12, 18, 15])) +
      series(1, 'Helper', 'AA2200', marker, x),
    first = dots ? 'valAx' : 'catAx'
  return readXml(
    `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:${kind}>${kind === 'barChart' ? '<c:barDir val="col"/>' : ''}${dots ? '<c:scatterStyle val="lineMarker"/>' : `<c:grouping val="${grouping}"/>`}${both}<c:axId val="1"/><c:axId val="2"/></c:${kind}><c:${first}><c:axId val="1"/><c:delete val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:${first}><c:valAx><c:axId val="2"/><c:delete val="1"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea><c:dispBlanksAs val="${blanks}"/></c:chart></c:chartSpace>`,
  )
}
it('H14 draws no zeros for a series that has no values, whatever the chart says about blank cells [cap:TC03]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  for (const kind of kinds)
    for (const blanks of ['gap', 'zero', 'span']) {
      const { opened } = openToDraw(chart(kind, blanks))
      if (opened.kind === 'kept') throw new Error(opened.why)
      const { instructions, targets } = drawChart(
          opened.chart,
          { x: 0, y: 0, width: 480, height: 288 },
          fonts,
          plainTheme(),
        ),
        text = seenIn(instructions).texts.map((t) => t.text)
      expect([kind, blanks, text.toSorted()]).toEqual([kind, blanks, ['12', '15', '18']])
      expect([kind, blanks, JSON.stringify(instructions).includes('AA2200')]).toEqual([kind, blanks, false])
      expect(targets.map((t) => t.value)).toEqual([12, 18, 15])
    }
})
