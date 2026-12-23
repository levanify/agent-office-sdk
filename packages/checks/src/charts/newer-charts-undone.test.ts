import type { OfficePackage } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { chartIn, type Alter, type ChartAtWork } from './uploaded-chart.ts'

const relation = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart',
  content = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
const data = { labels: ['Shoes', 'Hats', 'Phones'], series: [{ name: 'Sales', values: [30, 10, 20] }] }
const hosts: readonly (readonly [string, RegExp, () => ChartAtWork])[] = [
  ['deck', /^ppt\/slides\/[^/]+\.xml$/, () => chartIn.deck({ kind: 'treemap', data })],
  ['document', /^word\/document\.xml$/, () => chartIn.text({ kind: 'treemap', data })],
  ['sheet', /^xl\/drawings\/[^/]+\.xml$/, () => chartIn.sheet({ kind: 'treemap', data: { range: 'Sheet1!A1:B4' } })],
]
const withOwnFallback =
  (holder: RegExp): Alter =>
  (pack) => {
    for (const path of pack.paths.filter((p) => holder.test(p)))
      pack.setBytes(
        path,
        new TextEncoder().encode(
          (pack.text(path) ?? '').replace('This chart needs Office 2016 or newer.', 'The words of Office itself'),
        ),
      )
  }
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
const around = (pack: OfficePackage, holder: RegExp): unknown => ({
  holder: pack.paths.filter((p) => holder.test(p)).map((p) => pack.text(p)),
  labels: pack.paths.filter((p) => p.includes('/charts/')).map((p) => [p, pack.contentType(p)]),
  links: pack.paths.flatMap((p) => pack.relations(p).flatMap((r) => (r.target.includes('/charts/') ? [r] : []))),
})

describe('undo after a newer chart became an ordinary one', () => {
  it.each(hosts)('H12 gives back the words for older Office around a chart in a %s [cap:SH-55]', (_, holder, make) => {
    const work = make().altered(withOwnFallback(holder)),
      before = around(work.pack(), holder)
    expect(JSON.stringify(before)).toContain('The words of Office itself')
    const { undo } = work.run('setSeries', { series: 1, kind: 'column', mayLose: true })
    expect(work.says().kind).toBe('column')
    expect(JSON.stringify(around(work.pack(), holder))).not.toContain('The words of Office itself')
    expect(undo()).toBeUndefined()
    expect(around(work.pack(), holder)).toEqual(before)
  })
  it.each(hosts)('H12 gives back the labels that Office wrote on a chart in a %s [cap:SH-55]', (_, holder, make) => {
    const work = make().altered(asOlder),
      before = around(work.pack(), holder)
    const { undo } = work.run('setSeries', { series: 1, kind: 'column', mayLose: true })
    expect(undo()).toBeUndefined()
    expect(around(work.pack(), holder)).toEqual(before)
  })
  it('H12 keeps a later move of a slide chart when its change of kind is undone [cap:SH-55]', () => {
    const work = chartIn.deck({ kind: 'treemap', data }),
      { undo } = work.run('setSeries', { series: 1, kind: 'column', mayLose: true })
    work.run('setPosition', { shapes: ['Slide 1/Chart 1'], x: 100, y: 120 })
    expect(undo()).toBeUndefined()
    const pack = work.pack(),
      slide = pack.paths
        .filter((p) => /^ppt\/slides\/[^/]+\.xml$/.test(p))
        .map((p) => pack.text(p))
        .join('')
    expect(slide).toMatch(/<p:xfrm><a:off x="1270000" y="1524000"\/>/)
    expect(work.again().says()).toMatchObject({ kind: 'treemap' })
  })
})
