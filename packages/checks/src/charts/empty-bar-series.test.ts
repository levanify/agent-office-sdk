import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, openChart, openToDraw, plainTheme } from '@office/draw'
import { readXml, writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'

const sales =
  '<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Sales</c:v></c:tx><c:spPr><a:solidFill><a:srgbClr val="116699"/></a:solidFill></c:spPr><c:val><c:numLit><c:ptCount val="3"/><c:pt idx="0"><c:v>12</c:v></c:pt><c:pt idx="1"><c:v>18</c:v></c:pt><c:pt idx="2"><c:v>15</c:v></c:pt></c:numLit></c:val></c:ser>'
const helper = '<c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:v>Helper</c:v></c:tx></c:ser>'
const group = (series: string, x: number) =>
  `<c:barChart><c:barDir val="col"/><c:grouping val="stacked"/>${series}<c:axId val="${x}"/><c:axId val="${x + 1}"/></c:barChart>`
const axes = (x: number) =>
  `<c:catAx><c:axId val="${x}"/><c:delete val="1"/><c:axPos val="b"/><c:crossAx val="${x + 1}"/></c:catAx><c:valAx><c:axId val="${x + 1}"/><c:delete val="1"/><c:axPos val="l"/><c:crossAx val="${x}"/></c:valAx>`
function chart(groups: string, extra = '', legend = '') {
  return readXml(
    `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea>${groups}${axes(1)}${extra}</c:plotArea>${legend}</c:chart></c:chartSpace>`,
  )
}
it('H14 keeps the known columns when a series on either axis pair lacks its values [cap:TC03]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  for (const xml of [chart(group(sales + helper, 1)), chart(group(sales, 1) + group(helper, 3), axes(3))]) {
    const saved = writeXml(xml),
      { opened, notes } = openToDraw(xml)
    expect(notes).toEqual(['Series 2 (Helper) has no values. The chart shows the available numbers.'])
    if (opened.kind === 'kept') throw new Error(opened.why)
    const drawn = drawChart(opened.chart, { x: 0, y: 0, width: 480, height: 288 }, fonts, plainTheme()),
      bars = seenIn(drawn.instructions).paths.filter((p) => p.fill === '#116699')
    expect(bars).toHaveLength(3)
    expect((bars[1]?.box.height ?? 0) / (bars[0]?.box.height ?? 1)).toBeCloseTo(18 / 12)
    expect((bars[2]?.box.height ?? 0) / (bars[0]?.box.height ?? 1)).toBeCloseTo(15 / 12)
    expect(drawn.targets.map((t) => t.value)).toEqual([12, 18, 15])
    expect(writeXml(xml)).toEqual(saved)
    expect(openChart({ xml }).kind).toBe('kept')
  }
})
it('H14 leaves ordinary charts alone and keeps the frame if no numbers survive [cap:TC03]', () => {
  expect(openToDraw(chart(group(sales, 1))).notes).toEqual([])
  expect(openToDraw(chart(group(helper, 1))).opened.kind).toBe('kept')
})
it('H14 keeps negative and zero values apart from missing data and names an unnamed helper by index [cap:TC03]', async () => {
  const signed = sales
      .replace('>12<', '>-12<')
      .replace('>18<', '>0<')
      .replace('<c:pt idx="2"><c:v>15</c:v></c:pt>', ''),
    unnamed = helper.replace('<c:tx><c:v>Helper</c:v></c:tx>', ''),
    { opened, notes } = openToDraw(chart(group(signed + unnamed, 1)))
  expect(notes).toEqual(['Series 2 has no values. The chart shows the available numbers.'])
  if (opened.kind === 'kept') throw new Error(opened.why)
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url))),
    drawn = drawChart(opened.chart, { x: 0, y: 0, width: 480, height: 288 }, fonts, plainTheme())
  expect(drawn.targets.map((t) => t.value)).toEqual([-12])
  const { plot } = opened.chart.spec
  expect(plot.kind === 'axes' ? plot.groups[0].series[0].values.values : []).toEqual([-12, 0, null])
})
it('H14 keeps the legend and the priced series in line, area and mixed charts [cap:TC03]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  for (const kind of ['barChart', 'lineChart', 'areaChart']) {
    const plot = (lines: string) =>
      kind === 'barChart'
        ? group(lines, 1)
        : group(lines, 1)
            .replaceAll('barChart', kind)
            .replace('<c:barDir val="col"/>', '')
            .replace('stacked', 'standard')
    for (const groups of [plot(sales + helper), ...(kind === 'barChart' ? [] : [group(sales, 1) + plot(helper)])]) {
      const xml = chart(groups, '', '<c:legend><c:legendPos val="b"/></c:legend>'),
        saved = writeXml(xml),
        { opened, notes } = openToDraw(xml)
      expect(opened.kind).toBe('editable')
      if (opened.kind === 'kept') continue
      const drawn = drawChart(opened.chart, { x: 0, y: 0, width: 480, height: 288 }, fonts, plainTheme())
      expect(seenIn(drawn.instructions).texts.map((t) => t.text)).toEqual(expect.arrayContaining(['Sales', 'Helper']))
      expect(drawn.targets.map((t) => t.value)).toEqual([12, 18, 15])
      expect(notes).toEqual(['Series 2 (Helper) has no values. The chart shows the available numbers.'])
      expect(writeXml(xml)).toEqual(saved)
    }
    expect(openToDraw(chart(plot(helper))).opened.kind).toBe('kept')
  }
})
it('H14 draws the filled dots of a scatter chart when another series has no y values [cap:TC03]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url))),
    numbers = (name: string, values: readonly number[]) =>
      `<c:${name}><c:numLit><c:ptCount val="3"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numLit></c:${name}>`,
    series = (at: number, name: string, y: string) =>
      `<c:ser><c:idx val="${at}"/><c:order val="${at}"/><c:tx><c:v>${name}</c:v></c:tx>${numbers('xVal', [1, 2, 3])}${y}</c:ser>`,
    plot = (lines: string) =>
      readXml(
        `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:scatterChart><c:scatterStyle val="lineMarker"/>${lines}<c:axId val="1"/><c:axId val="2"/></c:scatterChart><c:valAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:valAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea><c:legend><c:legendPos val="b"/></c:legend></c:chart></c:chartSpace>`,
      ),
    xml = plot(series(0, 'Sales', numbers('yVal', [12, 18, 15])) + series(1, 'Helper', '')),
    saved = writeXml(xml),
    { opened, notes } = openToDraw(xml)
  if (opened.kind === 'kept') throw new Error(opened.why)
  const drawn = drawChart(opened.chart, { x: 0, y: 0, width: 480, height: 288 }, fonts, plainTheme())
  expect(seenIn(drawn.instructions).texts.map((t) => t.text)).toEqual(expect.arrayContaining(['Sales', 'Helper']))
  expect(drawn.targets.map((t) => t.value)).toEqual([12, 18, 15])
  expect(notes).toEqual(['Series 2 (Helper) has no values. The chart shows the available numbers.'])
  expect(writeXml(xml)).toEqual(saved)
  expect(openToDraw(plot(series(1, 'Helper', ''))).opened.kind).toBe('kept')
})
