import { readFile } from 'node:fs/promises'
import { isRefusal } from '@office/core'
import { readDeck } from '@office/deck'
import { drawChart, loadFonts, plainTheme } from '@office/draw'
import { chartFacts } from '@office/draw/editor'
import { writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { chartIn, type ChartAtWork } from './uploaded-chart.ts'

const data = (values: readonly number[], labels = ['East', 'West']) => ({ labels, series: [{ name: 'Revenue', values }] })
const pin = { slicePin: { series: 'Revenue', point: 'East', endAt: 90 } }
const facts = (work: ChartAtWork) => {
  const { deck } = readDeck(work.file()), at = deck.charts.find(work.name)
  if (isRefusal(at)) throw new Error(at.message)
  return chartFacts(deck, at)
}

it('H16 keeps the selected pie edge pinned after value changes and reordering [cap:TC12]', () => {
  const work = chartIn.deck({ kind: 'pie', data: data([1, 3]) })
  work.run('setChartStyle', pin)
  work.run('setChartStyle', pin)
  const next = work.again(), change = next.run('setChartData', { data: data([3, 1]) })
  expect(facts(next)).toMatchObject({ turned: 180, slicePin: { series: 1, point: 1, endAt: 90 } })
  expect(writeXml(next.files().xml, false)).toContain('<c:firstSliceAng val="180"')
  expect(change.undo()).toBeUndefined()
  expect(facts(next)).toMatchObject({ turned: 0, slicePin: { point: 1 } })
  next.run('setChartData', { data: data([3, 1], ['West', 'East']) })
  expect(facts(next)).toMatchObject({ turned: 90, slicePin: { point: 2 } })
  next.run('setChartData', { data: data([3], ['West']) })
  expect(facts(next)?.turned).toBe(90)
  expect(facts(next)).not.toHaveProperty('slicePin')
})

it('H14 aligns a second ring exactly and stores the nearest native whole degree [cap:TC12]', async () => {
  const work = chartIn.deck({ kind: 'doughnut', data: { labels: ['A', 'B'], series: [{ name: 'One', values: [1, 3] }, { name: 'Two', values: [1, 6] }] } })
  work.run('setChartStyle', { slicePin: { series: 2, point: 1, endAt: 180 } })
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  const { targets } = drawChart(work.again().chart(), { x: 0, y: 0, width: 600, height: 300 }, fonts, plainTheme())
  const sector = targets.find((t) => t.series === 2 && t.point === 1)?.sector
  if (sector === undefined) throw new Error('Missing second ring')
  expect(sector.from + sector.sweep).toBeCloseTo(180, 8)
  expect(facts(work)).toMatchObject({ turned: 129, slicePin: { point: 1, series: 2, endAt: 180 } })
  work.run('setChartStyle', { turned: 10 })
  expect(facts(work)).not.toHaveProperty('slicePin')
  expect(facts(work)?.turned).toBe(10)
})

it('H07 refuses ambiguous, empty and contradictory pins and can release a pin explicitly [cap:TC12]', () => {
  const work = chartIn.deck({ kind: 'pie', data: data([0, 1], ['A', 'A']) })
  for (const point of ['A', 1, 3]) expect(work.ask('setChartStyle', { slicePin: { series: 1, point, endAt: 180 } })).toMatchObject({ refused: 'invalid' })
  const slicePin = { series: 1, point: 2, endAt: 270 }
  expect(work.ask('setChartStyle', { slicePin, turned: 5 })).toMatchObject({ refused: 'invalid' })
  expect(work.ask('setChartStyle', { slicePin: { ...slicePin, endAt: 12 } })).toMatchObject({ refused: 'invalid' })
  expect(chartIn.deck().ask('setChartStyle', { slicePin })).toMatchObject({ refused: 'not_that_kind' })
  work.run('setChartStyle', { slicePin })
  work.run('setChartStyle', { slicePin: null })
  expect(facts(work)).not.toHaveProperty('slicePin')
  expect(facts(work)?.turned).toBe(270)
})

it('H05 retains the hole and pin on reselection and applies a simultaneous point edit [cap:TC12]', () => {
  const work = chartIn.deck({ kind: 'doughnut', data: data([1, 3]) })
  work.run('setChartStyle', { ...pin, hole: 37 })
  const edit = { series: 'all', kind: 'doughnut', points: [{ point: 'East', label: 'Tracked' }] }
  work.run('setSeries', edit)
  work.run('setSeries', edit)
  expect(writeXml(work.again().files().xml, false)).toContain('Tracked')
  expect(facts(work)).toMatchObject({ hole: 37, slicePin: { series: 1, point: 1, endAt: 90 } })
})

it('H16 follows the visible sector through pie and doughnut conversions and subsequent refresh [cap:TC12]', () => {
  const work = chartIn.deck({ kind: 'pie', data: data([1, 3]) })
  work.run('setChartStyle', pin)
  for (const kind of ['pie', 'doughnut', 'pie']) {
    work.run('setSeries', { series: 'all', kind })
    expect.soft(facts(work)).toMatchObject({ slicePin: { series: 1, point: 1, endAt: 90 } })
  }
  const next = work.again()
  next.run('setChartData', { data: data([3, 1]) })
  expect(writeXml(next.files().xml, false)).toContain('<c:firstSliceAng val="180"')
})

it('H05 releases a hidden ring pin on pie conversion and restores the original ring on undo [cap:TC12]', () => {
  const work = chartIn.deck({ kind: 'doughnut', data: { labels: ['A', 'B'], series: [{ name: 'One', values: [1, 3] }, { name: 'Two', values: [3, 1] }] } })
  const slicePin = { series: 2, point: 1, endAt: 90 }
  work.run('setChartStyle', { slicePin, hole: 27 })
  const change = work.run('setSeries', { series: 'all', kind: 'pie' })
  expect(facts(work)).not.toHaveProperty('slicePin')
  expect(facts(work)?.turned).toBe(180)
  expect(change.undo()).toBeUndefined()
  expect(facts(work)).toMatchObject({ hole: 27, turned: 180, slicePin })
})
