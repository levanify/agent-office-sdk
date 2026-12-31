import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, plainTheme } from '@office/draw'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'
import { chartIn, inXml } from './uploaded-chart.ts'

async function shifts(kind: 'column' | 'stacked_column' | 'bar' | 'line', x: number, y: number) {
  const data = { labels: ['A', 'B'], series: [{ name: 'Change', values: [24, -18] }] }
  const work = chartIn.deck({ kind, data })
  work.run('setAxis', { axis: 'values', least: -40, most: 40 })
  work.run('setChartText', { labels: { shows: ['value'] } })
  const fonts = await loadFonts((f) => readFile(new URL('../../../draw/fonts/' + f, import.meta.url)))
  const frame = { x: 0, y: 0, width: 650, height: 330 }
  function labels(dx: number, dy: number) {
    const moved = [0, 1]
      .map(
        (i) =>
          `<c:dLbl><c:idx val="${i}"/><c:layout><c:manualLayout><c:x val="${dx}"/><c:y val="${dy}"/></c:manualLayout></c:layout><c:showVal val="1"/></c:dLbl>`,
      )
      .join('')
    const file = work.altered(inXml((xml) => xml.replace('<c:dLbls>', '<c:dLbls>' + moved)))
    const { instructions } = drawChart(file.chart(), frame, fonts, plainTheme())
    const { texts } = seenIn(instructions)
    return (value: string) => {
      const found = texts.filter((t) => t.text === value)
      if (found.length !== 1 || !found[0]) throw new Error('Expected one label for ' + value)
      return found[0]
    }
  }
  const start = labels(0, 0),
    end = labels(x, y)
  const change = (text: string) => ({ x: end(text).x - start(text).x, y: end(text).y - start(text).y })
  return { gain: change('24'), loss: change('-18') }
}
it('H14 moves the loss below the column and the gain above it [cap:TC11]', async () => {
  const moved = await shifts('column', 0, -0.06)
  expect(moved.gain.x).toBeCloseTo(0, 6)
  expect(moved.gain.y).toBeCloseTo(-19.8, 6)
  expect(moved.loss.x).toBeCloseTo(0, 6)
  expect(moved.loss.y).toBeCloseTo(19.8, 6)
})
it('H14 reverses the horizontal shift below zero, and the vertical one if the names run from top to bottom [cap:TC11]', async () => {
  const moved = await shifts('bar', 0.1, -0.05)
  expect(moved.gain.x).toBeCloseTo(65, 6)
  expect(moved.gain.y).toBeCloseTo(16.5, 6)
  expect(moved.loss.x).toBeCloseTo(-65, 6)
  expect(moved.loss.y).toBeCloseTo(16.5, 6)
})
it('H14 reverses only the vertical shift on a negative stacked column [cap:TC11]', async () => {
  const moved = await shifts('stacked_column', 0.08, -0.1)
  expect(moved.gain.x).toBeCloseTo(52, 6)
  expect(moved.gain.y).toBeCloseTo(-33, 6)
  expect(moved.loss.x).toBeCloseTo(52, 6)
  expect(moved.loss.y).toBeCloseTo(33, 6)
})
it('H14 keeps the saved vertical direction on a negative line point [cap:TC11]', async () => {
  expect((await shifts('line', 0, -0.1)).loss.y).toBeCloseTo(-33, 6)
})
