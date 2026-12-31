import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, openToDraw, plainTheme } from '@office/draw'
import { readXml, writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'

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
