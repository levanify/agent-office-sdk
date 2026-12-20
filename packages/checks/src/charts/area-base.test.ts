import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, plainTheme } from '@office/draw'
import { writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'
import { chartIn } from './uploaded-chart.ts'

const data = { labels: ['Below', 'Blank', 'Above', 'Zero', 'End'], series: [{ name: 'A', values: [30, null, 60, 0, null] }, { name: 'B', values: [50, 15, 70, 0, 20] }] }
const frame = { x: 0, y: 0, width: 740, height: 440 }
const base = { axis: 'values', unit: 100, unitShown: false, shown: true, format: '0%', least: 0, most: 150, every: 50 }
const note = '100% on the value axis represents 100'
const face = () => loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))

it('H14 positions area layers against the same target after reordering and reversing the axis [cap:TC09]', async () => {
  const fonts = await face(), work = chartIn.deck({ kind: 'stacked_area', data })
  work.run('setChartStyle', { areaBlanks: 'gap' })
  work.run('setSeries', { series: 'B', colour: '#AA2255' })
  const compare = (backwards: boolean) => {
    work.run('setAxis', { ...base, backwards })
    const opened = work.again(), { instructions, targets } = drawChart(opened.chart(), frame, fonts, plainTheme())
    const { texts, paths } = seenIn(instructions), tick = (text: string) => texts.find((t) => t.text === text)?.y ?? NaN
    const top = (point: number) => targets.find((t) => t.series === 2 && t.point === point)
    const zero = top(4)?.frame.y ?? NaN, scale = tick('100%') - tick('0%')
    expect(((top(1)?.frame.y ?? NaN) - zero) / scale).toBeCloseTo(0.8)
    expect(((top(3)?.frame.y ?? NaN) - zero) / scale).toBeCloseTo(1.3)
    expect(targets.some((t) => t.point === 2 || t.point === 5)).toBe(false)
    expect(paths.some((p) => p.fill === '#AA2255')).toBe(true)
    expect.soft(opened.says().notes).toContain(note)
    return targets.find((t) => t.value === 70)?.seriesId
  }
  const series = compare(false)
  expect(series).toBeDefined()
  work.run('moveSeries', { series: 'B', to: 1 })
  expect(compare(true)).toBe(series)
})

it('H05 restores the fixed area base after normalizing and never targets inferred or zero-base shares [cap:TC09]', async () => {
  const fonts = await face(), work = chartIn.deck({ kind: 'stacked_area', data })
  work.run('setAxis', base)
  work.run('setChartStyle', { areaBlanks: 'interpolate' })
  const change = work.run('setSeries', { series: 'all', kind: 'percent_area' })
  const opened = work.again(), xml = writeXml(opened.files().xml, false), { targets } = drawChart(opened.chart(), frame, fonts, plainTheme())
  expect(xml).toContain('<c:grouping val="percentStacked"')
  expect(xml.includes('<c:dispUnits>')).toBe(false)
  expect(opened.says().notes.join(' ')).toContain('zero base')
  expect(opened.says().notes.join(' ')).toContain('interpolated')
  expect(targets.filter((t) => t.point === 2).map((t) => t.value)).toEqual([15])
  expect(targets.some((t) => t.point === 4 || t.point === 5)).toBe(false)
  expect(change.undo()).toBeUndefined()
  const fixed = work.again()
  expect(fixed.says().rows[1]).toContain('missing')
  expect(drawChart(fixed.chart(), frame, fonts, plainTheme()).targets.filter((t) => t.point === 4).map((t) => t.value)).toEqual([0, 0])
  expect(fixed.says().notes).toContain(note)
})

it('H09 retains a custom area target and raw values on retry across native hosts [cap:TC09]', () => {
  for (const make of [chartIn.deck, chartIn.sheet, chartIn.text]) {
    const work = make({ kind: 'stacked_area' }), rows = work.says().rows
    for (let n = 0; n < 2; n++) work.run('setAxis', { ...base, unit: 125 })
    expect(work.ask('setAxis', { ...base, unit: 0 })).toHaveProperty('refused', 'invalid')
    const opened = work.again(), xml = writeXml(opened.files().xml, false)
    expect(xml).toContain('<c:areaChart>')
    expect(xml).toContain('<c:grouping val="stacked"')
    expect(xml.match(/<c:custUnit val="125"/g)).toHaveLength(1)
    expect(opened.says().rows).toEqual(rows)
    expect.soft(opened.says().notes).toContain('100% on the value axis represents 125')
  }
})
