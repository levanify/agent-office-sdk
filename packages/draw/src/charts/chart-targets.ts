import { cosine, sine } from '../layout/turning.ts'
import type { Frame } from '../model/drawing.ts'
import { numberAt } from './chart-scales.ts'
import type { ChartSpec } from './chart-spec.ts'
import type { Drawn } from './draw-bars.ts'
import { gaugeTarget } from './gauge-values.ts'
import { shownSeries } from './find-in-chart.ts'

export interface Sector {
  readonly inner: number
  readonly from: number
  readonly sweep: number
}
export interface ChartTarget {
  readonly sector?: Sector
  readonly series: number
  readonly seriesId: number
  readonly point: number
  readonly key: number
  readonly value: number
  readonly axis: 'first' | 'second'
  readonly frame: Frame
  readonly radius?: number
}

export function chartTargetAt(
  targets: readonly ChartTarget[],
  { x, y }: { readonly x: number; readonly y: number },
): ChartTarget | undefined {
  return targets.findLast(({ frame, radius, sector }) => {
    const dx = x - frame.x,
      dy = y - frame.y
    if (radius !== undefined) {
      const a = dx - radius,
        b = dy - radius,
        distance = a * a + b * b
      if (distance > radius * radius) return false
      if (sector === undefined) return true
      const { inner, from, sweep } = sector
      if (distance < inner * inner) return false
      if (sweep >= 360) return true
      const after = cosine(from) * a + sine(from) * b >= 0
      const before = cosine(from + sweep) * a + sine(from + sweep) * b < 0
      return sweep > 180 ? after || before : after && before
    }
    return dx >= 0 && dy >= 0 && dx < frame.width && dy < frame.height
  })
}

export function chartTargets(spec: ChartSpec, layers: readonly Drawn[], bounds: Frame): readonly ChartTarget[] {
  const { plot } = spec,
    list = shownSeries(spec)
  const indexed = new Map(list.map((line, i) => [line.number, { line, series: i + 1 }]))
  const second = new Set(
    plot.kind === 'axes' ? plot.groups.flatMap((g) => (g.on === 'second' ? g.series.map((s) => s.number) : [])) : [],
  )
  const targets: ChartTarget[] = []
  for (const layer of layers)
    for (const { series: seriesId, row, region } of layer.marks) {
      const found = indexed.get(seriesId)
      if (found === undefined || region === undefined) continue
      const { line, series } = found,
        key = 'keys' in line ? line.keys[row] : plot.kind === 'dots' ? undefined : plot.rows.keys[row]
      const value =
        spec.finance?.kind === 'gauge'
          ? gaugeTarget(spec.finance, seriesId, row)?.value
          : numberAt('keys' in line ? line.y : line.values, row)
      if (key === undefined || value === undefined) continue
      const axis = second.has(seriesId) ? 'second' : 'first',
        data = { series, seriesId, point: row + 1, key, value, axis } as const
      if ('radius' in region) {
        const { x, y, radius } = region
        if (radius > 0)
          targets.push({
            ...data,
            radius,
            ...('sector' in region ? { sector: region.sector } : {}),
            frame: { x: x - radius, y: y - radius, width: radius * 2, height: radius * 2 },
          })
      } else {
        const x = Math.max(region.x, bounds.x),
          y = Math.max(region.y, bounds.y)
        const width = Math.min(region.x + region.width, bounds.x + bounds.width) - x,
          height = Math.min(region.y + region.height, bounds.y + bounds.height) - y
        if (width > 0 && height > 0) targets.push({ ...data, frame: { x, y, width, height } })
      }
    }
  return targets
}
