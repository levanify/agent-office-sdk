import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, plainTheme } from '@office/draw'
import { expect, it } from 'vitest'
import { chartIn, inXml } from './uploaded-chart.ts'
import { seenIn } from './drawn-marks.ts'

async function ticks(variant: 'shared' | 'signed' | 'second' | 'explicit' | 'line' | 'plain') {
  const data = {
    labels: ['A', 'B', 'C', 'D'],
    series: [{ name: 'North', values: [12, 32, variant === 'signed' ? -18 : 18, 40] }],
  }
  const work = chartIn.deck({ kind: variant === 'line' ? 'line' : 'column', data })
  if (variant !== 'line')
    work.run('addSeries', {
      kind: 'line',
      axis: variant === 'second' ? 'second' : 'first',
      data: { series: [{ name: 'South', values: [8, 22, 30, 18] }] },
    })
  work.run('setAxis', { axis: 'values', shown: true, ...(variant === 'explicit' ? { format: '0.0%' } : {}) })
  if (variant === 'second') work.run('setAxis', { axis: 'second_values', shown: true })
  const file =
    variant === 'plain'
      ? work
      : work.altered(
          inXml((xml) =>
            xml.replace(/<c:lineChart>.*?<\/c:lineChart>/s, (line) =>
              line.replace(/<c:grouping [^>]*\/>/, '<c:grouping val="percentStacked"/>'),
            ),
          ),
        )
  const fonts = await loadFonts((f) => readFile(new URL('../../../draw/fonts/' + f, import.meta.url)))
  const { instructions } = drawChart(file.chart(), { x: 0, y: 0, width: 740, height: 440 }, fonts, plainTheme())
  const text = seenIn(instructions).texts.map((t) => t.text)
  expect(text).toContain('A')
  return text
}
it('H14 keeps the shared column axis in units when the line is percent stacked [cap:TC11]', async () => {
  const labels = await ticks('shared')
  expect(labels).toContain('45')
  expect(labels.join(' ')).not.toContain('%')
})
it('H14 shows a loss on the shared column axis in units below zero [cap:TC11]', async () => {
  const labels = await ticks('signed')
  expect(labels).toContain('-30')
  expect(labels.join(' ')).not.toContain('%')
})
it('H14 leaves the other axis in percent when the line has its own scale [cap:TC11]', async () => {
  const labels = await ticks('second')
  expect(labels).toContain('45')
  expect(labels).toContain('100%')
})
it('H14 respects an explicit percentage format on the shared scale [cap:TC11]', async () => {
  expect(await ticks('explicit')).toContain('4500.0%')
})
it('H14 still shows percent ticks on a percent stacked line alone [cap:TC11]', async () => {
  expect(await ticks('line')).toContain('100%')
})
it('H14 keeps a standard combination scale in units [cap:TC11]', async () => {
  expect(await ticks('plain')).toContain('45')
})
