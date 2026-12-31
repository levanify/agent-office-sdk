import { each, isRefusal } from '@office/core'
import { child, childrenOf, element, mapElements, numberAt, type Element } from '@office/ooxml'
import { makeChart, seriesOf } from './chart.ts'
import { openChart } from './chart-files.ts'
import type { Plot } from './chart-spec.ts'
import type { ChartToDraw } from './newer-charts.ts'
import { readName } from './read-data.ts'

const numbersOf: ReadonlyMap<string, 'c:val' | 'c:yVal'> = new Map([
  ['c:barChart', 'c:val'],
  ['c:lineChart', 'c:val'],
  ['c:areaChart', 'c:val'],
  ['c:scatterChart', 'c:yVal'],
])
function withoutValues(plot: Plot, empty: ReadonlySet<number>): Plot {
  const marked = <S extends { readonly number: number }>(s: S): S =>
    empty.has(s.number) ? { ...s, withoutValues: true } : s
  if (plot.kind === 'dots') return { ...plot, series: each(plot.series, marked) }
  if (plot.kind !== 'axes') return plot
  const { sharedPoints } = plot
  return {
    ...plot,
    groups: each(plot.groups, (g) => ({ ...g, series: each(g.series, marked) })),
    ...(sharedPoints === undefined
      ? {}
      : { sharedPoints: { ...sharedPoints, series: sharedPoints.series.map(marked) } }),
  }
}
export function openWithEmptySeries(root: Element): ChartToDraw | undefined {
  const names = new Map<number, string>()
  const xml = mapElements(root, (group) => {
    const numbers = numbersOf.get(group.name)
    if (numbers === undefined) return group
    const format = childrenOf(group, 'c:ser')
      .map((s) => child(s, numbers))
      .map((held) => child(child(child(held, 'c:numRef'), 'c:numCache') ?? child(held, 'c:numLit'), 'c:formatCode'))
      .find((code) => code !== undefined)
    const children = group.children.map((s) => {
      if (typeof s === 'string' || s.name !== 'c:ser' || child(s, numbers) !== undefined) return s
      const index = numberAt(child(s, 'c:idx'), 'val')
      if (index === undefined) return s
      names.set(index, readName(child(s, 'c:tx'))?.text ?? '')
      return {
        ...s,
        children: [
          ...s.children,
          element(numbers, {}, [element('c:numLit', {}, format === undefined ? [] : [format])]),
        ],
      }
    })
    return { ...group, children }
  })
  if (names.size === 0) return undefined
  const opened = openChart({ xml })
  if (opened.kind === 'kept') return undefined
  const { spec } = opened.chart
  const all = seriesOf(spec)
  if (!all.some((s) => ('y' in s ? s.y : s.values).values.some((v) => typeof v === 'number'))) return undefined
  const chart = makeChart({ ...spec, plot: withoutValues(spec.plot, new Set(names.keys())) })
  if (isRefusal(chart)) return undefined
  return {
    opened: { ...opened, chart },
    notes: [...names].map(
      ([index, name]) =>
        `Series ${all.findIndex((s) => s.number === index) + 1}${name === '' ? '' : ` (${name})`} has no values. The chart shows the available numbers.`,
    ),
  }
}
