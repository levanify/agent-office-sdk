import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, plainTheme } from '@office/draw'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'
import { chartIn, inXml } from './uploaded-chart.ts'

const frame = { x: 0, y: 0, width: 600, height: 300 }
interface Ends {
  readonly least?: number
  readonly most?: number
}
interface Made {
  readonly gone: readonly number[]
  readonly backwards?: number
  readonly first?: Ends
  readonly second?: Ends
}

async function drawn({ gone, backwards, first = {}, second = {} }: Made) {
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
  work.run('setAxis', { axis: 'values', shown: true, ...first })
  work.run('setAxis', { axis: 'second_values', shown: true, ...second })
  let i = 0
  const file = work.altered(
      inXml((s) =>
        s.replace(/<c:valAx>.*?<\/c:valAx>/gs, (axis) => {
          i += 1
          const turned = i === backwards ? axis.replace('val="minMax"', 'val="maxMin"') : axis
          return gone.includes(i) ? turned.replace('<c:delete val="0"', '<c:delete val="1"') : turned
        }),
      ),
    ),
    fonts = await loadFonts((f) => readFile(new URL(`../../../draw/fonts/${f}`, import.meta.url))),
    { instructions } = drawChart(file.chart(), frame, fonts, plainTheme()),
    { paths, texts } = seenIn(instructions),
    bars = paths.filter((p) => p.fill === '#155577'),
    line = paths.find((p) => p.stroke === '#B42330' && p.box.height > 0)
  if (!line?.clip || bars.length !== 4) throw new Error('A mark is missing')
  const { y, height } = line.clip,
    share = (at: number): number => (at - y - 1) / (height - 2)
  return {
    bars: bars.map((b) => ({ top: share(b.box.y), foot: share(b.box.y + b.box.height) })),
    line: share(line.box.y),
    words: texts.map((t) => t.text),
  }
}

it('H14 keeps the direction of a deleted second value axis for its line [cap:TC11]', async () => {
  const { bars, line } = await drawn({ gone: [2], backwards: 2, first: { least: 0, most: 400 } })
  for (const bar of bars) expect(bar.foot).toBeCloseTo(1, 2)
  expect(line).toBeCloseTo(0, 2)
})
it('H14 keeps the line upright when only the axis that is left runs backwards [cap:TC11]', async () => {
  const { bars, line } = await drawn({ gone: [2], backwards: 1, first: { least: 0, most: 400 } })
  for (const bar of bars) expect(bar.top).toBeCloseTo(0, 2)
  expect(line).toBeCloseTo(1, 2)
})
it('H14 hangs the bars from the top when their deleted value axis runs backwards [cap:TC11]', async () => {
  const { bars, line } = await drawn({ gone: [1], backwards: 1 })
  for (const bar of bars) expect(bar.top).toBeCloseTo(0, 2)
  expect(bars[3]?.foot).toBeCloseTo(300 / 350, 2)
  expect(line).toBeCloseTo(1, 2)
})
it('H14 makes room on the second value axis for the fixed end of a deleted first one [cap:TC11]', async () => {
  const { bars, words } = await drawn({ gone: [1], first: { most: 600 } })
  expect(1 - (bars[3]?.top ?? 0)).toBeCloseTo(300 / 700, 2)
  expect(words).toContain('70000%')
})
it('H14 makes room on the second value axis for the fixed start of a deleted first one [cap:TC11]', async () => {
  const { words } = await drawn({ gone: [1], first: { least: -200 } })
  expect(words).toContain('-30000%')
  expect(words).toContain('40000%')
})
it('H14 leaves the first value axis alone when a deleted second one has a fixed end [cap:TC11]', async () => {
  const { words } = await drawn({ gone: [2], second: { most: 1000 } })
  expect(words).toContain('350')
  expect(words).not.toContain('1,200')
})
