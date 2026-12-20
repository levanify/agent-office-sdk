import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, plainTheme } from '@office/draw'
import { writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'
import { chartIn } from './uploaded-chart.ts'

const data = { labels: ['Below', 'Above', 'Credit'], series: [{ name: 'A', values: [30, 60, -20] }, { name: 'B', values: [50, 70, -10] }] }
const base = { axis: 'values', unit: 100, unitShown: false, shown: true, format: '0%' }
const frame = { x: 0, y: 0, width: 740, height: 440 }
const note = '100% on the value axis represents 100'

it('H14 draws raw quantities against a fixed target above and below 100% after rotation [cap:TC02]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  const work = chartIn.deck({ kind: 'stacked_column', data })
  work.run('setAxis', { ...base, least: -50, most: 150, every: 50 })
  for (const kind of ['stacked_column', 'stacked_bar']) {
    work.run('setSeries', { series: 'all', kind })
    const opened = work.again(), { instructions, targets } = drawChart(opened.chart(), frame, fonts, plainTheme())
    const tall = kind === 'stacked_column', { texts } = seenIn(instructions)
    const tick = (text: string) => {
      const mark = texts.find((t) => t.text === text)
      if (mark === undefined) throw new Error(`No ${text} tick`)
      return tall ? mark.y : mark.x
    }
    const full = Math.abs(tick('100%') - tick('0%'))
    expect(targets.map((t) => t.value).sort((a, b) => a - b)).toEqual([-20, -10, 30, 50, 60, 70])
    for (const [index, expected] of [0.8, 1.3, 0.3].entries()) {
      const length = targets.filter((t) => t.point === index + 1).reduce((sum, t) => sum + (tall ? t.frame.height : t.frame.width), 0)
      expect(length / full).toBeCloseTo(expected)
    }
    expect.soft(opened.says().notes).toContain(note)
  }
})

it('H06 reports clipped targets in display units and rejects invalid bases without mutation [cap:TC02]', () => {
  const work = chartIn.deck({ kind: 'stacked_column', data }), rival = work.twin()
  const change = work.run('setAxis', { ...base, unit: 125, most: 100 })
  expect(rival.run('setAxis', { ...base, unit: 150 })).toHaveProperty('recorded')
  expect(rival.also(change.recorded)).toBe('clash')
  const old = work.files().xml
  for (const unit of [0, -1, '100', Infinity]) expect(work.ask('setAxis', { ...base, unit })).toHaveProperty('refused', 'invalid')
  expect(work.files().xml).toEqual(old)
  const opened = work.again()
  expect(writeXml(opened.files().xml, false)).toContain('<c:custUnit val="125"')
  expect.soft(opened.says().notes).toContain('Some numbers lie outside the value axis, which was set to end at 80%')
  expect.soft(opened.says().notes).toContain('100% on the value axis represents 125')
  expect(change.undo()).toBeUndefined()
  expect(work.says().notes).toEqual([])
})

it('H05 removes the display denominator when switching to automatic category percentages [cap:TC02]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  for (const kind of ['bar', 'column']) {
    const work = chartIn.deck({ kind: 'stacked_' + kind, data })
    work.run('setAxis', { ...base, every: 25, minorEvery: 5 })
    const change = work.run('setSeries', { series: 'all', kind: 'percent_' + kind })
    const opened = work.again(), xml = writeXml(opened.files().xml, false)
    expect(xml).toContain('<c:grouping val="percentStacked"')
    expect.soft(xml.includes('<c:dispUnits>')).toBe(false)
    expect.soft(xml.includes('<c:minorUnit')).toBe(false)
    expect.soft(seenIn(drawChart(opened.chart(), frame, fonts, plainTheme()).instructions).texts.map((t) => t.text)).toContain('100%')
    expect(change.undo()).toBeUndefined()
    expect.soft(work.again().says().notes).toContain(note)
  }
})

it('H09 retains fixed targets in native chart parts after edits and retries across hosts [cap:TC02]', () => {
  for (const make of [chartIn.deck, chartIn.text, chartIn.sheet]) {
    const work = make({ kind: 'stacked_bar' })
    work.run('setAxis', base)
    work.run('setAxis', base)
    work.run('setChartData', { data: make === chartIn.sheet ? { range: 'Sheet1!A1:C3' } : data })
    const opened = work.again(), xml = writeXml(opened.files().xml, false)
    expect(xml).toContain('<c:grouping val="stacked"')
    expect(xml.match(/<c:builtInUnit val="hundreds"/g)).toHaveLength(1)
    expect(xml).toContain('formatCode="0%"')
    expect(opened.says().rows).toEqual(work.says().rows)
    expect.soft(opened.says().notes).toContain(note)
  }
})
