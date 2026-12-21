import { readFile } from 'node:fs/promises'
import { isRefusal } from '@office/core'
import { readDeck } from '@office/deck'
import { drawChart, loadFonts, plainTheme } from '@office/draw'
import { chartFacts } from '@office/draw/editor'
import { writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'
import { chartIn, type ChartAtWork } from './uploaded-chart.ts'

const data = (cost: number) => ({ labels: ['Open', 'Sales', 'Returns', 'Cost', 'Close'], series: [{ name: 'Step', values: [100, 30, -5, cost, null] }] })
const connectors = { colour: '#2362BD', width: 2.5, dash: 'dashed' }
const bridge = () => chartIn.deck({ kind: 'bridge', data: data(-15) })
function panel(work: ChartAtWork) {
  const { deck } = readDeck(work.file()), at = deck.charts.find(work.name)
  if (isRefusal(at)) throw new Error(at.message)
  return chartFacts(deck, at)
}

it('H14 applies the same connector ink across all bridge steps without moving bars [cap:TC04]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  const work = bridge()
  const view = () => {
    const { targets, instructions } = drawChart(work.again().chart(), { x: 0, y: 0, width: 620, height: 310 }, fonts, plainTheme())
    return { targets, joins: seenIn(instructions).paths.filter((p) => p.stroke === connectors.colour) }
  }
  const before = view()
  expect(before.joins).toHaveLength(0)
  const change = work.run('setFinanceParts', { connectors }), after = view()
  expect(after.targets).toEqual(before.targets)
  expect(after.joins).toHaveLength(4)
  for (const join of after.joins) expect(join.box.height).toBeCloseTo(0)
  expect(work.again().says().rows.at(-1)).toEqual(['Close', '110', 'yes'])
  expect(change.undo()).toBeUndefined()
  expect(view()).toEqual(before)
  work.run('setFinanceParts', { connectors })
  work.run('setChartData', { data: data(-155) })
  expect(view().joins).toHaveLength(4)
  expect(work.again().says().rows.at(-1)).toEqual(['Close', '-30', 'yes'])
})

it('H09 retains connector styles by identity on renamed and refreshed native bridge lines [cap:TC04]', () => {
  const work = bridge()
  work.run('setSeries', { series: 'Connector 1', name: 'Join' })
  work.run('setFinanceParts', { connectors })
  work.run('setFinanceParts', { connectors })
  work.run('setFinanceParts', { totals: [1, 4, 5], connectors: { width: 3 } })
  const reopened = work.again(), xml = writeXml(reopened.files().xml, false)
  expect(xml.match(/<a:srgbClr val="2362BD"/g)).toHaveLength(3)
  expect(xml.match(/<a:prstDash val="dash"/g)).toHaveLength(3)
  expect(xml.match(/<a:ln w="38100"/g)).toHaveLength(3)
  expect(xml).toContain('Join')
  expect(panel(reopened)).toMatchObject({ totals: [1, 4, 5], connectors: { width: 3, dash: 'dashed', ink: '#2362BD' } })
})

it('H07 refuses invalid bridge line styles atomically and distinguishes other chart kinds [cap:TC04]', () => {
  const work = bridge(), before = work.files().xml
  for (const invalid of [{ colour: 'red' }, { width: -1 }, { dash: 'arrows' }, { width: 1585 }, { width: '2' }, { other: true }]) {
    expect(work.ask('setFinanceParts', { totals: [1], connectors: invalid })).toHaveProperty('refused', 'invalid')
  }
  expect(work.files().xml).toEqual(before)
  expect(chartIn.deck().ask('setFinanceParts', { connectors })).toHaveProperty('refused', 'not_that_kind')
})
