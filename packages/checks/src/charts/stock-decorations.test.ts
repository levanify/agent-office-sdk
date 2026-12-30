import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, openToDraw, openChart, plainTheme } from '@office/draw'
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
    lines: paths.filter((p) => p.box.width > 150 && p.box.height > 0 && p.stroke !== undefined).length,
    wicks: paths.filter((p) => p.stroke === '#116699').map((p) => p.box.height),
    numbers: drawn.targets.map((t) => t.value),
    bodies: paths.filter((p) => p.fill !== undefined && p.box.width < 150 && p.box.height > 5).length,
  }
}
it('H14 draws each stock line and only the requested high-low lines and up-down bars [cap:TC11]', async () => {
  for (const rows of [prices, prices.slice(1)]) {
    for (const range of [true, false])
      for (const bars of [false, true]) {
        const xml = stock(rows, range, bars),
          ordinary = range && bars === (rows.length === 4)
        expect(openChart({ xml }).kind).toBe(ordinary ? 'editable' : 'kept')
        const result = await inspect(xml)
        expect(result.lines).toBe(rows.length)
        expect(result.numbers).toEqual(rows.flat())
        expect(result.wicks).toHaveLength(range ? 3 : 0)
        expect(result.bodies).toBe(bars ? 3 : 0)
        expect(openChart({ xml }).kind).toBe(ordinary ? 'editable' : 'kept')
      }
  }
})
it('H14 leaves unsupported stock counts as frames', () => {
  for (const rows of [prices.slice(2), [...prices, [1, 2, 3]]])
    expect(openToDraw(stock(rows, false, false)).opened.kind).toBe('kept')
})
it('H14 keeps a gap in a stock line, a true zero and a negative quote apart [cap:TC11]', async () => {
  const xml = stock(
    [
      [23, 0, 24],
      [30, 27, 29],
      [15, -3, 17],
      [29, null, 19],
    ],
    false,
    true,
  )
  const { numbers, bodies } = await inspect(xml)
  expect(numbers).toEqual([23, 0, 24, 30, 27, 29, 15, -3, 17, 29, 19])
  expect(bodies).toBe(2)
  expect(openToDraw(xml).notes.join(' ')).toContain('not edited')
})
it('H14 keeps mixed stock and volume plots out of the fallback', () => {
  const xml = readXml(
    writeXml(stock(prices, false, true)).replace(
      '<c:stockChart>',
      '<c:barChart><c:barDir val="col"/></c:barChart><c:stockChart>',
    ),
  )
  expect(openToDraw(xml).opened.kind).toBe('kept')
})
