import { describe, expect, it } from 'vitest'
import { chartIn, inXml, type ChartAtWork } from './uploaded-chart.ts'

const kinds = ['funnel', 'treemap', 'sunburst'] as const
const made = (kind: string): ChartAtWork => chartIn.sheet({ kind, data: { range: 'Sheet1!A1:B4' } })
const cell = (work: ChartAtWork, at: string, value: number): void => {
  work.run('setCells', { at: `Sheet1!${at}`, values: [[value]] })
}
const numbers = (work: ChartAtWork): unknown => work.says().rows?.map((row) => row.at(-1))
const labels = (work: ChartAtWork): boolean => {
  const pack = work.pack(),
    path = pack.paths.find((p) => /\/charts\/chart[^/]*\.xml$/.test(p)) ?? ''
  return pack.text(path)?.includes('<cx:dataLabels') === true
}

describe('newer charts that follow cells', () => {
  it.each(kinds)(
    'H09 keeps the other numbers and the labels of a %s when one cell falls below zero [cap:SH-55]',
    (kind) => {
      const work = made(kind)
      cell(work, 'B3', -20)
      expect(numbers(work)).toEqual(['10', '-20', '30'])
      expect(labels(work)).toBe(true)
      const again = work.again()
      expect(numbers(again)).toEqual(['10', '-20', '30'])
      cell(again, 'B3', 20)
      expect(numbers(again)).toEqual(['10', '20', '30'])
      expect(labels(again)).toBe(true)
    },
  )
  it.each(kinds)('H09 keeps the labels of a %s whose cells are all zero for a while [cap:SH-55]', (kind) => {
    const work = made(kind)
    for (const at of ['B2', 'B3', 'B4']) cell(work, at, 0)
    const again = work.again()
    cell(again, 'B2', 7)
    expect(numbers(again)).toEqual(['7', '0', '0'])
    expect(labels(again)).toBe(true)
  })
  it.each(kinds)('H12 opens a %s that names its cells and holds no copy of the numbers [cap:SH-55]', (kind) => {
    const work = made(kind)
    work.run('setSeries', { series: 1, points: [{ point: 3, colour: '#445566' }] })
    const bare = work.altered(inXml((text) => text.replaceAll(/<cx:lvl\b[^>]*>.*?<\/cx:lvl>/gs, '')))
    expect(bare.says()).toMatchObject({ kind })
    expect(bare.says().rows).toEqual(work.says().rows)
    cell(bare, 'B2', 55)
    const again = bare.again()
    expect(numbers(again)).toEqual(['55', '20', '30'])
    expect(JSON.stringify(again.files().xml)).toContain('445566')
  })
})
