import { isRefusal } from '@office/core'
import { attribute, child, childrenOf, withChildren, type Element } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { ChartShelf, shelfContext } from '../changing/chart-shelf.ts'
import { addChart } from '../edits/chart/add-chart.ts'
import { setChartData } from '../edits/chart/set-chart-data.ts'
import { setChartText } from '../edits/chart/set-chart-text.ts'
import { setSeries } from '../edits/chart/set-series.ts'
import { changeBetween, marksLostRow, withChange } from './chart-changes.ts'
import { faultsIn } from './chart-faults.ts'
import { openChart, type ChartFiles } from './chart-files.ts'
import { chartSays } from './chart-says.ts'

type Edit = Pick<typeof setSeries, 'prepare'>
const people = (labels: readonly string[], values: readonly number[]): object => ({
  data: { labels, series: [{ name: 'People', values }] },
})
function shelfWith(files?: ChartFiles): ChartShelf {
  const shelf = new ChartShelf('deck'),
    ready = addChart.prepare(
      shelf,
      { on: 'page', kind: 'funnel', title: 'Steps', ...people(['Leads', 'Calls', 'Deals'], [200, 100, 50]) },
      shelfContext(),
    )
  if (isRefusal(ready)) throw new Error(ready.message)
  ready.run(shelf)
  if (files !== undefined) shelf.charts.put(shelf.names[0] ?? '', files)
  return shelf
}
const filesOf = (shelf: ChartShelf): ChartFiles => {
  const files = shelf.charts.files(shelf.names[0] ?? '')
  if (files === undefined) throw new Error('The chart is missing')
  return files
}
function after(files: ChartFiles, edit: Edit, input: object): ChartFiles {
  const shelf = shelfWith(files),
    ready = edit.prepare(shelf, { chart: shelf.names[0], ...input }, shelfContext())
  if (isRefusal(ready)) throw new Error(ready.message)
  ready.run(shelf)
  return filesOf(shelf)
}
const seriesIn = (xml: Element): Element | undefined =>
  child(child(child(child(xml, 'cx:chart'), 'cx:plotArea'), 'cx:plotAreaRegion'), 'cx:series')
const styled = ({ xml }: ChartFiles): readonly (string | undefined)[] =>
  childrenOf(seriesIn(xml), 'cx:dataPt').map((p) => attribute(p, 'idx'))
const titleOf = (files: ChartFiles): string | undefined => {
  const read = openChart(files)
  return read.kind === 'kept' ? read.why : chartSays(read.chart).title
}
const inSeries = (e: Element, change: (series: Element) => Element): Element =>
  e.name === 'cx:series'
    ? change(e)
    : withChildren(
        e,
        e.children.map((c) => (typeof c === 'string' ? c : inSeries(c, change))),
      )

describe('changes of the newer charts', () => {
  const start = filesOf(shelfWith()),
    dealsRed = after(start, setSeries, { series: 'People', points: [{ point: 'Deals', colour: '#aa0000' }] })
  it('H04 keeps a new title when a colour that was chosen at the same time arrives [cap:SH-55]', () => {
    const both = withChange(after(start, setChartText, { title: 'Newer title' }), changeBetween(start, dealsRed))
    expect(titleOf(both)).toBe('Newer title')
    expect(styled(both)).toEqual(['2'])
    expect(faultsIn(both, true)).toEqual([])
  })
  it('H04 puts a colour on its own row after a row was added above it, and knows when that row is gone [cap:SH-55]', () => {
    const colour = changeBetween(start, dealsRed),
      longer = after(start, setChartData, people(['Visits', 'Leads', 'Calls', 'Deals'], [900, 200, 100, 50])),
      shorter = after(start, setChartData, people(['Leads', 'Calls'], [200, 100]))
    expect(styled(withChange(longer, colour))).toEqual(['3'])
    expect(marksLostRow(longer, colour)).toBe(false)
    expect(marksLostRow(shorter, colour)).toBe(true)
  })
  it('H04 finds the faults of a newer chart that would not open well [cap:SH-55]', () => {
    const broken = (change: (series: Element) => Element): readonly string[] =>
      faultsIn({ ...dealsRed, xml: inSeries(dealsRed.xml, change) }, true)
    expect(faultsIn(dealsRed, true)).toEqual([])
    expect(broken((s) => withChildren(s, s.children.toReversed()))).toContain(
      'cx:series has its parts in the wrong order',
    )
    expect(
      broken((s) =>
        withChildren(
          s,
          s.children.map((c) =>
            typeof c !== 'string' && c.name === 'cx:dataPt' ? { ...c, attributes: { idx: '9' } } : c,
          ),
        ),
      ),
    ).toContain('A style belongs to a point that is gone')
    expect(faultsIn({ ...dealsRed, workbook: undefined }, true)).toContain('There is no workbook')
    expect(
      faultsIn({ ...dealsRed, workbook: after(start, setChartData, people(['A'], [1])).workbook }, true),
    ).toContain('cx:numDim does not agree with the workbook')
  })
})
