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
    `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:stockChart>${series}${wick}${bars}<c:axId val="1"/><c:axId val="2"/></c:stockChart><c:catAx><c:axId val="1"/><c:delete val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:delete val="1"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`,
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
  return {
    wicks: paths
      .filter((p) => p.stroke === '#116699')
      .toSorted((a, b) => a.box.x - b.box.x)
      .map((p) => p.box.height),
    numbers: drawn.targets.map((t) => t.value),
    bodies: paths.filter((p) => p.fill !== undefined && p.box.width < 150 && p.box.height > 5).length,
  }
}
it('H14 keeps a complete range and the other quotes when the open or close is missing [cap:TC11]', async () => {
  for (const missing of [[25], [21], [21, 25]]) {
    const full = await inspect(stock(prices)),
      part = await inspect(stock(prices.map((row) => row.map((n) => (missing.includes(n) ? null : n)))))
    expect(full.wicks).toHaveLength(3)
    expect(part.wicks).toEqual(full.wicks)
    expect((part.wicks[1] ?? 0) / (part.wicks[0] ?? 1)).toBeCloseTo(11 / 15)
    expect(part.numbers).toEqual(full.numbers.filter((n) => !missing.includes(n)))
    expect(part.bodies).toBe(2)
    expect(full.bodies).toBe(3)
  }
})
it('H14 draws high and low without a close in a three-series chart and keeps zero distinct from blank [cap:TC11]', async () => {
  const row = await inspect(
    stock([
      [30, 27, 29],
      [15, -3, 17],
      [29, null, 19],
    ]),
  )
  expect(row.wicks).toHaveLength(3)
  expect(row.numbers).toContain(-3)
  expect(row.numbers).not.toContain(0)
  expect(
    (
      await inspect(
        stock([
          [30, 27, 29],
          [15, -3, 17],
          [29, 0, 19],
        ]),
      )
    ).numbers,
  ).toContain(0)
})
it('H14 leaves the existing gap for a missing range endpoint', async () => {
  for (const missing of [27, 16]) {
    const row = await inspect(stock(prices.map((r) => r.map((n) => (n === missing ? null : n)))))
    expect(row.wicks).toHaveLength(2)
    expect(row.numbers).toHaveLength(8)
  }
})
