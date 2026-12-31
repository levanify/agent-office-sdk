import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, plainTheme } from '@office/draw'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'
import { chartIn, inXml } from './uploaded-chart.ts'

async function ticks(percent: readonly ('barChart' | 'lineChart')[]) {
  const labels = ['Q1', 'Q2', 'Q3', 'Q4'],
    work = chartIn.deck({
      kind: 'column',
      data: { labels, series: [{ name: 'Orders', values: [0.22, 0.31, 0.27, 0.4] }] },
    })
  work.run('addSeries', {
    kind: 'line',
    axis: 'first',
    data: { series: [{ name: 'Returns', values: [0.03, 0.05, 0.04, 0.06] }] },
  })
  work.run('setAxis', { axis: 'values', shown: true })
  const file = work.altered(
      inXml((xml) =>
        percent.reduce(
          (now, group) => now.replace(new RegExp(`(<c:${group}>.*?<c:grouping val=")[^"]*`, 's'), '$1percentStacked'),
          xml.replaceAll(/<c:dLblPos [^>]*\/>/g, ''),
        ),
      ),
    ),
    fonts = await loadFonts((f) => readFile(new URL('../../../draw/fonts/' + f, import.meta.url))),
    { instructions } = drawChart(file.chart(), { x: 0, y: 0, width: 740, height: 440 }, fonts, plainTheme())
  return seenIn(instructions).texts.map((t) => t.text)
}
it('H14 leaves room above a percent line on the axis of ordinary columns with small numbers [cap:TC11]', async () => {
  const seen = await ticks(['lineChart'])
  expect(seen).toContain('1.20')
  expect(seen.join(' ')).not.toContain('%')
})
it('H14 ends the axis of percent columns at 100% [cap:TC11]', async () => {
  const seen = await ticks(['barChart'])
  expect(seen).toContain('100%')
  expect(seen).not.toContain('120%')
})
