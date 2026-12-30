import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, openToDraw, plainTheme } from '@office/draw'
import { readXml, writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'

const prices = [
  [23, 21, 24],
  [30, 27, 29],
  [15, 16, 17],
  [29, 25, 19],
]
function stock(rows: readonly (readonly (number | null)[])[], range = true, bodies = rows.length === 4) {
  const series = rows
    .map((values, index) => {
      const points = values.map((v, i) => (v === null ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)).join('')
      return `<c:ser><c:idx val="${index}"/><c:order val="${index}"/><c:val><c:numLit><c:ptCount val="3"/>${points}</c:numLit></c:val></c:ser>`
    })
    .join('')
  const wick = range
    ? '<c:hiLowLines><c:spPr><a:ln><a:solidFill><a:srgbClr val="116699"/></a:solidFill></a:ln></c:spPr></c:hiLowLines>'
    : ''
  const bars = bodies ? '<c:upDownBars><c:upBars/><c:downBars/></c:upDownBars>' : ''
  return readXml(
    `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:stockChart>${series}${wick}${bars}<c:axId val="1"/><c:axId val="2"/></c:stockChart><c:catAx><c:axId val="1"/><c:delete val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:delete val="1"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea><c:legend><c:legendPos val="b"/></c:legend></c:chart></c:chartSpace>`,
  )
}
async function inspect(xml: ReturnType<typeof stock>) {
  const saved = writeXml(xml),
    { opened } = openToDraw(xml)
  expect(opened.kind).toBe('editable')
  if (opened.kind === 'kept') throw new Error(opened.why)
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url))),
    drawn = drawChart(opened.chart, { x: 0, y: 0, width: 480, height: 288 }, fonts, plainTheme()),
    { paths } = seenIn(drawn.instructions)
  expect(writeXml(xml)).toEqual(saved)
  const markers = paths.filter((p) => p.box.width === 5 && p.box.height === 5)
  return { prices: markers.filter((p) => p.box.y < 250).length, legend: markers.filter((p) => p.box.y >= 250).length }
}
it('H14 shows a marker at every quote and next to each stock legend name with or without bars and high-low lines [cap:TC11]', async () => {
  for (const rows of [prices, prices.slice(1)]) {
    const known = await inspect(stock(rows))
    expect(known).toEqual({ prices: rows.length * 3, legend: rows.length })
    for (const range of [false, true])
      for (const bodies of [false, true]) {
        expect(await inspect(stock(rows, range, bodies))).toEqual(known)
      }
  }
})
it('H14 keeps an explicitly hidden series marker out of both the plot and the legend [cap:TC11]', async () => {
  for (const bars of [true, false]) {
    const xml = writeXml(stock(prices, true, bars)).replace(
      '<c:val>',
      '<c:marker><c:symbol val="none"/></c:marker><c:val>',
    )
    expect(await inspect(readXml(xml))).toEqual({ prices: 9, legend: 3 })
  }
})
