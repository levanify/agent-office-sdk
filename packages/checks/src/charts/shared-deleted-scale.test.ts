import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, plainTheme } from '@office/draw'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'
import { chartIn, inXml } from './uploaded-chart.ts'

async function heights(remove: readonly number[], auto = false) {
  const work = chartIn.deck({
    data: { labels: ['A', 'B', 'C', 'D'], series: [{ name: 'Revenue', values: [150, 190, 260, 300] }] },
  })
  work.run('addSeries', {
    kind: 'line',
    axis: 'second',
    data: { series: [{ name: 'Margin', values: [0.12, 0.35, 0.19, 0.42], format: '0%' }] },
  })
  work.run('setSeries', { series: 'Margin', colour: '#B42330', smooth: false })
  work.run('setSeries', { series: 'Revenue', colour: '#155577' })
  for (const [axis, most] of [
    ['values', 400],
    ['second_values', 0.5],
  ] as const)
    work.run('setAxis', { axis, shown: true, ...(auto ? {} : { least: 0, most }) })
  let i = 0
  const file =
    remove.length === 0
      ? work
      : work.altered(
          inXml((s) =>
            s.replace(/<c:valAx>.*?<\/c:valAx>/gs, (a) =>
              remove.includes(++i) ? a.replace('<c:delete val="0"', '<c:delete val="1"') : a,
            ),
          ),
        )
  const fonts = await loadFonts((f) => readFile(new URL(`../../../draw/fonts/${f}`, import.meta.url)))
  const { instructions } = drawChart(file.chart(), { x: 0, y: 0, width: 600, height: 300 }, fonts, plainTheme())
  const paths = seenIn(instructions).paths
  const bars = paths.filter((p) => p.fill === '#155577')
  const line = paths.find((p) => p.stroke === '#B42330' && p.box.height > 0)
  expect(bars).toHaveLength(4)
  if (!line?.clip) throw Error('Missing margin line')
  const padding = 1,
    height = line.clip.height - 2 * padding
  return {
    bars: bars.map((p) => Number(Math.min(1, p.box.height / height).toFixed(6))),
    span: line.box.height / height,
  }
}
it('H14 clips revenue against the remaining margin scale when the first axis is deleted [cap:TC11]', async () => {
  const shown = await heights([1])
  expect(shown.bars).toEqual([1, 1, 1, 1])
  expect(shown.span).toBeCloseTo(0.3 / 0.5, 6)
})
it('H14 plots margin against revenue when the second value axis is deleted [cap:TC11]', async () => {
  const shown = await heights([2])
  expect(shown.span).toBeCloseTo(0.3 / 400, 6)
  expect(shown.bars).toEqual([0.375, 0.475, 0.65, 0.75])
})
it('H14 plots margin against revenue when both value axes are deleted [cap:TC11]', async () => {
  const shown = await heights([1, 2])
  expect(shown.span).toBeCloseTo(0.3 / 400, 6)
  expect(shown.bars).toEqual([0.375, 0.475, 0.65, 0.75])
})
it('H14 includes both series in the remaining automatic scale [cap:TC11]', async () => {
  const shown = await heights([1], true)
  expect(shown.span).toBeCloseTo(0.3 / 350, 6)
  expect(shown.bars).toEqual([0.428571, 0.542857, 0.742857, 0.857143])
})
it('H14 keeps independent scales when both value axes are present [cap:TC11]', async () => {
  const shown = await heights([])
  expect(shown.span).toBeCloseTo(0.3 / 0.5, 6)
  expect(shown.bars).toEqual([0.375, 0.475, 0.65, 0.75])
})
