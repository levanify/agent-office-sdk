import { checkPackage } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { chartIn, type Alter, type ChartAtWork } from './uploaded-chart.ts'

const relation = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart',
  content = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
const asOlder: Alter = (pack, chart) => {
  pack.setBytes(chart, pack.bytes(chart) ?? new Uint8Array(), content)
  for (const path of pack.paths) {
    const relations = pack.relations(path)
    if (relations.some((r) => r.target === chart))
      pack.setRelations(
        path,
        relations.map((r) => (r.target === chart ? { ...r, type: relation } : r)),
      )
  }
}
const data = { labels: ['Shoes', 'Hats', 'Phones'], series: [{ name: 'Sales', values: [30, 10, 20] }] }
const hosts: readonly (readonly [string, () => ChartAtWork])[] = [
  ['deck', () => chartIn.deck({ kind: 'treemap', data })],
  ['document', () => chartIn.text({ kind: 'treemap', data })],
  ['sheet', () => chartIn.sheet({ kind: 'treemap', data: { range: 'Sheet1!A1:B4' } })],
]
const labelOf = (work: ChartAtWork): unknown => {
  const pack = work.pack(),
    path = pack.paths.find((p) => /\/charts\/chart[^/]*\.xml$/.test(p)) ?? ''
  return {
    content: pack.contentType(path),
    relations: pack.paths.flatMap((p) => pack.relations(p).flatMap((r) => (r.target === path ? [r.type] : []))),
    faults: checkPackage(pack).map((f) => `${f.kind} ${f.message}`),
  }
}

describe('newer charts that Office saved as ordinary chart parts', () => {
  it.each(hosts)(
    'H12 changes such a chart in a %s and keeps its part and its link in agreement [cap:SH-55]',
    (_, make) => {
      const work = make().altered(asOlder)
      expect(labelOf(work)).toEqual({ content, relations: [relation], faults: [] })
      work.run('setChartText', { title: 'Sales by product' })
      expect(labelOf(work)).toEqual({ content, relations: [relation], faults: [] })
      expect(labelOf(work.again())).toEqual({ content, relations: [relation], faults: [] })
      expect(work.again().says()).toMatchObject({ kind: 'treemap', title: 'Sales by product' })
    },
  )
})
