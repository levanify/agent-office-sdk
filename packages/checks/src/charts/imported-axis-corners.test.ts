import { openToDraw } from '@office/draw'
import { readXml, writeXml } from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, plainTheme } from '@office/draw'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'
import { chartIn, inXml, type ChartAtWork } from './uploaded-chart.ts'

async function textsOf(chart: Parameters<typeof drawChart>[0]): Promise<readonly string[]> {
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  const drawn = drawChart(chart, { x: 0, y: 0, width: 600, height: 300 }, fonts, plainTheme())
  return seenIn(drawn.instructions).texts.map((t) => t.text)
}
const line = (labels: readonly (string | number)[]): ChartAtWork =>
  chartIn.deck({
    kind: 'line',
    data: {
      labels,
      ...(typeof labels[0] === 'number' ? { labelFormat: 'd mmm yy' } : {}),
      series: [{ name: 'Price', values: [30, 35, 34] }],
    },
  })
const units = (work: ChartAtWork) =>
  writeXml(work.again().files().xml, false).match(/<c:major(?:Time)?Unit [^>]+>/g) ?? []

it('H14 counts the fixed start of a deleted axis before it says that the other does not start at 0 [cap:TC11]', () => {
  const work = chartIn.deck({
    data: { labels: ['A', 'B', 'C'], series: [{ name: 'Revenue', values: [96, 98, 100] }] },
  })
  work.run('addSeries', { kind: 'line', axis: 'second', data: { series: [{ name: 'Index', values: [97, 98, 99] }] } })
  work.run('setAxis', { axis: 'values', shown: true, least: 0 })
  let n = 0
  const file = work.altered(
    inXml((xml) =>
      xml.replace(/<c:valAx>.*?<\/c:valAx>/gs, (axis) =>
        ++n === 1 ? axis.replace('<c:delete val="0"', '<c:delete val="1"') : axis,
      ),
    ),
  )
  expect(file.says().notes.join(' ')).not.toContain('not at 0')
})
it('H09 writes no date unit for a step between names [cap:TC11]', () => {
  const work = line(['North', 'East', 'West']).altered(
    inXml((xml) => xml.replaceAll('c:catAx', 'c:dateAx').replace(/<c:(?:lblAlgn|noMultiLvlLbl) [^>]+>/g, '')),
  )
  work.run('setAxis', { axis: 'labels', every: 2 })
  expect(units(work).filter((unit) => unit.includes('majorTimeUnit'))).toEqual([])
})
it('H09 draws a step in days as days when the base unit is missing [cap:TC11]', async () => {
  const work = line([45292, 45383, 45474]).altered(
    inXml((xml) =>
      xml
        .replace(/<c:baseTimeUnit [^>]+>/, '')
        .replace('</c:dateAx>', '<c:majorUnit val="91"/><c:majorTimeUnit val="days"/></c:dateAx>'),
    ),
  )
  expect(await textsOf(work.chart())).toEqual(expect.arrayContaining(['1 Jan 24', '1 Apr 24', '1 Jul 24']))
})

const values = (pt: string) =>
  `<c:val><c:numLit><c:formatCode>0%</c:formatCode><c:ptCount val="1"/><c:pt idx="0"><c:v>${pt}</c:v></c:pt></c:numLit></c:val>`
const series = (index: number, name: string, more = '') =>
  `<c:ser><c:idx val="${index}"/><c:order val="${index}"/><c:tx><c:v>${name}</c:v></c:tx>${more}</c:ser>`
const chart = (lines: string) =>
  readXml(
    `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${lines}<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:numFmt formatCode="General" sourceLinked="1"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`,
  )
it('H14 keeps the percent of an axis when the first series has no values [cap:TC03]', async () => {
  const { opened } = openToDraw(chart(series(0, 'Helper') + series(1, 'Share', values('0.4'))))
  if (opened.kind === 'kept') throw new Error(opened.why)
  expect((await textsOf(opened.chart)).filter((text) => text.endsWith('%')).length).toBeGreaterThan(2)
})
it('H14 counts a series without values by its place, as edits do [cap:TC03]', () => {
  const { notes } = openToDraw(chart(series(3, 'Share', values('0.4')) + series(7, 'Helper')))
  expect(notes).toEqual(['Series 2 (Helper) has no values. The chart shows the available numbers.'])
})
