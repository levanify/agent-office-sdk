import type { Chart } from '../../charts/chart.ts'
import { derivedNumbers } from '../../charts/derived.ts'
import { nameOf, shownSeries } from '../../charts/find-in-chart.ts'
type Cell = string | number | null
export interface GridOfChart {
  readonly kind: 'table' | 'dots'
  readonly heads: readonly string[]
  readonly rows: readonly (readonly string[])[]
  readonly fixedHeads: boolean
}
export const gridText = (value: Cell | undefined): string =>
  value === null || value === undefined ? '' : String(value)
export function gridOfChart({ spec }: Chart): GridOfChart {
  const { plot, finance } = spec
  if (plot.kind === 'dots')
    return {
      kind: 'dots',
      fixedHeads: true,
      heads: ['Series', 'x', 'y', ...(plot.sized ? ['Size'] : []), 'Label'],
      rows: plot.series.flatMap((s, n) =>
        s.keys.map((_, i) => [
          nameOf(s, n),
          gridText(s.x.values[i]),
          gridText(s.y.values[i]),
          ...(plot.sized ? [gridText(s.size?.values[i])] : []),
          gridText(s.labels?.cells?.texts[i]),
        ]),
      ),
    }
  const { levels } = plot.rows.labels,
    inner = levels[0],
    label = (i: number): string => gridText(inner?.[i]),
    make = (
      columns: readonly { readonly name: string; readonly values: readonly Cell[] }[],
      fixedHeads: boolean,
    ): GridOfChart => ({
      kind: 'table',
      fixedHeads,
      heads: ['', ...columns.map((c) => c.name)],
      rows: plot.rows.keys.map((_, i) => [label(i), ...columns.map((c) => gridText(c.values[i]))]),
    })
  if (spec.pareto !== undefined && plot.kind === 'axes') {
    const bars = plot.groups[0].series[0]
    return make([{ name: nameOf(bars, 0), values: bars.values.values }], false)
  }
  if (finance?.kind === 'bridge') return make([{ name: 'Step', values: finance.steps.values }], true)
  if (finance?.kind === 'football_field')
    return make(
      [
        { name: 'Low', values: finance.low.values },
        ...(finance.middle === undefined ? [] : [{ name: 'Middle', values: finance.middle.values }]),
        { name: 'High', values: finance.high.values },
      ],
      true,
    )
  const derived = derivedNumbers(spec)
  return make(
    shownSeries(spec)
      .filter((s) => !derived.has(s.number))
      .map((s, i) => ({ name: nameOf(s, i), values: 'keys' in s ? s.y.values : s.values.values })),
    false,
  )
}
export const readCell = (text: string): Cell => {
  const plain = text.trim(),
    n = Number(plain.replace(/(?<=\d),(?=\d{3}\b)/g, '').replace(/%$/, ''))
  return plain === '' ? null : Number.isFinite(n) ? (plain.endsWith('%') ? n / 100 : n) : plain
}
export function dataOfGrid({ kind, heads, rows }: GridOfChart): Readonly<Record<string, unknown>> {
  const filled = rows.filter((r) => r.some((c) => c.trim() !== ''))
  if (kind === 'table')
    return {
      labels: filled.map((r) => r[0] ?? ''),
      series: heads.slice(1).map((name, i) => ({ name, values: filled.map((r) => readCell(r[i + 1] ?? '')) })),
    }
  const sized = heads.length > 4,
    names = [...new Set(filled.map((r) => r[0] ?? ''))]
  return {
    points: names.map((name) => {
      const own = filled.filter((r) => (r[0] ?? '') === name),
        texts = own.map((r) => {
          const t = (r.at(-1) ?? '').trim()
          return t === '' ? null : t
        })
      return {
        name,
        x: own.map((r) => readCell(r[1] ?? '')),
        y: own.map((r) => readCell(r[2] ?? '')),
        ...(sized ? { size: own.map((r) => readCell(r[3] ?? '')) } : {}),
        ...(texts.some((t) => t !== null) ? { texts } : {}),
      }
    }),
  }
}
