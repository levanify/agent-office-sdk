import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, plainTheme } from '@office/draw'
import { writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { chartIn } from './uploaded-chart.ts'

const reverse = { series: 'all', to: 'reverse' }
const data = { labels: ['First', 'Gap', 'Last'], series: [{ name: 'A', values: [10, null, 0] }, { name: 'B', values: [30, 40, 50] }, { name: 'C', values: [60, 20, 40] }] }

it('H04 reverses one whole area stack with the same IDs and rejects a conflicting order [cap:TC08]', () => {
  const work = chartIn.deck({ kind: 'stacked_area', data })
  work.run('setSeries', { series: 'C', colour: '#AA2255' })
  work.run('setChartStyle', { areaBlanks: 'gap' })
  const before = work.says(), peer = work.twin(), competing = work.twin()
  const edit = work.run('moveSeries', reverse)
  expect(peer.also(edit.recorded)).toBeUndefined()
  expect(peer.says()).toEqual(work.says())
  competing.run('moveSeries', { series: 3, to: 1 })
  expect(competing.also(edit.recorded)).toBe('clash')
  const opened = work.again()
  expect(opened.says().columns).toEqual(['Label', 'C', 'B', 'A'])
  expect(opened.says().rows).toEqual([['First', '60', '30', '10'], ['Gap', '20', '40', 'missing'], ['Last', '40', '50', '0']])
  expect(opened.says().notes.join(' ')).toContain('whole stack')
  expect(writeXml(opened.files().xml, false)).toContain('AA2255')
  expect(edit.undo()).toBeUndefined()
  expect(work.again().says()).toEqual(before)
  expect(peer.says().columns).toEqual(['Label', 'C', 'B', 'A'])
})

it('H14 keeps real targets and interpolates only missing observations after reversing area layers [cap:TC08]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  for (const kind of ['stacked_area', 'percent_area']) {
    const work = chartIn.text({ kind, data })
    work.run('setChartStyle', { areaBlanks: 'interpolate' })
    const targets = () => drawChart(work.again().chart(), { x: 0, y: 0, width: 740, height: 440 }, fonts, plainTheme()).targets
    const original = targets(), first = original.find((t) => t.value === 10)
    expect(first).toBeDefined()
    work.run('moveSeries', reverse)
    const after = targets(), moved = after.find((t) => t.value === 10)
    expect(moved).toMatchObject({ series: 3, seriesId: first?.seriesId, key: first?.key })
    expect(moved?.frame.y ?? NaN).toBeLessThan(first?.frame.y ?? NaN)
    expect(after.filter((t) => t.point === 2).map((t) => t.value).sort((a, b) => a - b)).toEqual([20, 40])
    expect(after.find((t) => t.value === 0)?.series).toBe(3)
    work.run('moveSeries', reverse)
    expect(targets()).toEqual(original)
  }
})

it('H09 reverses worksheet references by identity even when layer names repeat [cap:TC08]', () => {
  const work = chartIn.sheet({ kind: 'stacked_area' })
  work.run('setCells', { at: 'Sheet1!B1', values: [['Same', 'Same']] })
  work.run('moveSeries', reverse)
  work.run('setCells', { at: 'Sheet1!B2', values: [[72, 16]] })
  const again = work.again()
  expect(again.says().columns).toEqual(['Label', 'Same', 'Same'])
  expect(again.says().rows[0]).toEqual(['a', '16', '72'])
  const pack = again.pack()
  expect(pack.text(pack.paths.find((p) => /^xl\/charts\/chart\d+\.xml$/.test(p)) ?? '')).toContain('$B$2:$B$4')
})

it('H04 refuses unsupported reversals without changing a series named all [cap:TC08]', () => {
  const work = chartIn.deck({ kind: 'stacked_area', data: { ...data, series: [{ name: 'all', values: [2, 4, 8] }] } })
  const before = work.says()
  expect(work.ask('moveSeries', reverse)).toHaveProperty('refused', 'not_that_kind')
  expect(work.ask('moveSeries', { series: 1, to: 'reverse' })).toHaveProperty('refused', 'invalid')
  expect(work.says()).toEqual(before)
  for (const kind of ['area', 'combo', 'stacked_bar']) expect(chartIn.deck({ kind }).ask('moveSeries', reverse)).toHaveProperty('refused', 'not_that_kind')
  work.run('addSeries', { data: { series: [{ name: 'More', values: [1, 2, 3] }] } })
  work.run('moveSeries', { series: 'all', to: 2 })
  expect(work.says().columns.at(-1)).toBe('all')
})
