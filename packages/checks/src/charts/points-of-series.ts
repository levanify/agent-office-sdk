import type { Chart } from '@office/draw'

type Plot = Chart['spec']['plot']
type Line = Extract<Plot, { readonly kind: 'rings' }>['series'][number]
export const linesOf = ({ spec: { plot } }: Chart): readonly Line[] =>
  plot.kind === 'axes'
    ? plot.groups.flatMap((g) => g.series)
    : plot.kind === 'pie'
      ? [plot.shown, ...plot.notShown]
      : plot.kind === 'rings' || plot.kind === 'blocks'
        ? plot.series
        : []
export function seriesPoints(chart: Chart, name: string): readonly string[] {
  const { plot } = chart.spec,
    series =
      plot.kind === 'dots'
        ? plot.series.find((s) => s.name?.text === name)
        : linesOf(chart).find((s) => s.name?.text === name),
    keys = plot.kind === 'dots' ? (series !== undefined && 'keys' in series ? series.keys : []) : plot.rows.keys
  const coloured = new Set(series?.points.map((p) => p.key)),
    labelled = new Set(series?.labels?.points.map((p) => p.key))
  return keys.flatMap((key, i) =>
    coloured.has(key) || labelled.has(key)
      ? [[String(i), ...(coloured.has(key) ? ['colour'] : []), ...(labelled.has(key) ? ['label'] : [])].join(' ')]
      : [],
  )
}
