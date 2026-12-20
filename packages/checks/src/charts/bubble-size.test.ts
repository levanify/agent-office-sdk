import { readFile } from 'node:fs/promises'
import { chartTargetAt, drawChart, loadFonts, plainTheme } from '@office/draw'
import { writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'
import { chartIn } from './uploaded-chart.ts'

const data = { points: [{ name: 'Weight', x: [1, 2], y: [2, 1], size: [1, 4] }] }

it('H14 uses area or diameter for bubble targets and scales both radii together [cap:TC14]', async () => {
  const work = chartIn.deck({ kind: 'bubble', data })
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  const radii = () => {
    const { targets, instructions } = drawChart(work.again().chart(), { x: 0, y: 0, width: 600, height: 300 }, fonts, plainTheme())
    const painted = seenIn(instructions).paths.filter((p) => p.fill === '#B42865' && p.path.includes('C'))
    expect(painted).toHaveLength(targets.length)
    return targets.map((target, i) => {
      const { x, y, width, height } = target.frame
      expect(painted[i]?.box.width).toBeCloseTo(width)
      expect(painted[i]?.box.height).toBeCloseTo(height)
      expect(chartTargetAt(targets, { x: x + width / 2, y: y + height / 2 })).toEqual(target)
      return target.radius ?? 0
    })
  }
  work.run('setChartStyle', { bubbleSize: 'area', bubbleScale: 50, colours: ['#B42865'] })
  const [a = 0, b = 0] = radii()
  expect(a).toBeGreaterThan(0)
  expect(b / a).toBeCloseTo(2)
  work.run('setChartStyle', { bubbleSize: 'diameter' })
  const [c = 0, d = 0] = radii()
  expect(d / c).toBeCloseTo(4)
  expect(d).toBeCloseTo(b)
  work.run('setChartStyle', { bubbleScale: 100 })
  expect(radii()).toEqual([2 * c, 2 * d])
  work.run('setChartStyle', { bubbleScale: 0 })
  expect(radii()).toEqual([])
})

it('H09 preserves native bubble settings across retry and undo and refuses invalid sizes [cap:TC14]', () => {
  const work = chartIn.deck({ kind: 'bubble', data }), before = work.says().rows
  const xml = (): string => writeXml(work.again().files().xml, false)
  const original = xml(), style = { bubbleSize: 'diameter', bubbleScale: 300 }
  for (const invalid of [{ bubbleSize: 'height' }, { bubbleScale: 301 }, { bubbleScale: -1 }, { bubbleScale: 1.5 }]) {
    expect(work.ask('setChartStyle', { ...style, ...invalid })).toMatchObject({ refused: 'invalid' })
  }
  expect(xml()).toEqual(original)
  const change = work.run('setChartStyle', style)
  expect(xml()).toContain('<c:sizeRepresents val="w"')
  expect(change.undo()).toBeUndefined()
  expect(xml()).toEqual(original)
  work.run('setChartStyle', style)
  work.run('setChartStyle', style)
  expect(xml().match(/<c:sizeRepresents\b/g)).toHaveLength(1)
  expect(xml()).toContain('<c:bubbleScale val="300"')
  expect(work.again().says().rows).toEqual(before)
  expect(chartIn.deck().ask('setChartStyle', style)).toMatchObject({ refused: 'not_that_kind' })
})
