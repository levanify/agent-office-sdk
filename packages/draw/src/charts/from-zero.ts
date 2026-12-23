import { isRefusal, type Refusal } from '@office/core'
import { kindRules } from './chart-rules.data.ts'
import { makeChart, type Chart, type Wrong } from './chart.ts'
import type { Axis, Plot } from './chart-spec.ts'
import { valueExtent, type Blanks } from './chart-scales.ts'
import { liesCloseTogether, type Extent } from './scale.ts'

type AxesPlot = Extract<Plot, { readonly kind: 'axes' }>
type On = 'first' | 'second'
const asGaps: Readonly<Blanks> = { shown: 'gap', errorsToo: false }
const isFilled = (plot: AxesPlot, on: On): boolean =>
  plot.groups.some((g) => g.on === on && !kindRules[g.kind].stroked && g.stack !== 'percent')
function onFilled(plot: Plot, change: (axis: Axis, seen: () => Extent | undefined, on: On) => Axis): Plot {
  if (plot.kind !== 'axes') return plot
  const next = (on: On): Axis | undefined => {
    const axis = plot[on]?.y
    return axis === undefined || axis.log !== undefined || !isFilled(plot, on)
      ? axis
      : change(axis, () => valueExtent(plot, on, false, asGaps), on)
  }
  const first = next('first') ?? plot.first.y,
    second = next('second')
  if (first === plot.first.y && second === plot.second?.y) return plot
  return {
    ...plot,
    first: { ...plot.first, y: first },
    second: plot.second === undefined || second === undefined ? undefined : { ...plot.second, y: second },
  }
}

function heldAtZero(axis: Axis, seen: Extent | undefined): Axis {
  if (seen === undefined || !liesCloseTogether(seen)) return axis
  if (seen.least > 0)
    return axis.least === undefined && (axis.most === undefined || axis.most > 0) ? { ...axis, least: 0 } : axis
  return axis.most === undefined && (axis.least === undefined || axis.least < 0) ? { ...axis, most: 0 } : axis
}
const extentIn = (plot: Plot | undefined, on: On): Extent | undefined =>
  plot?.kind !== 'axes' || plot[on] === undefined ? undefined : valueExtent(plot, on, false, asGaps)
export function withNothingCut(after: Plot, before: Plot | undefined): Plot {
  return onFilled(after, (axis, extent, on) => {
    const seen = axis.least === 0 || axis.most === 0 ? extent() : undefined
    if (seen === undefined) return axis
    if (axis.least === 0 && seen.least < 0)
      return (extentIn(before, on)?.least ?? 0) < 0 ? axis : { ...axis, least: undefined }
    return axis.most === 0 && seen.most > 0 && (extentIn(before, on)?.most ?? 0) <= 0
      ? { ...axis, most: undefined }
      : axis
  })
}
export function fromZero(after: Plot, before?: Plot): Plot {
  const open = new Set<On>()
  if (before !== undefined)
    onFilled(before, (axis, extent, on) => {
      const seen = extent(),
        isSet = axis.least !== undefined || axis.most !== undefined
      if (axis.least !== 0 && axis.most !== 0 && (isSet || (seen !== undefined && liesCloseTogether(seen))))
        open.add(on)
      return axis
    })
  return onFilled(withNothingCut(after, before), (axis, seen, on) => (open.has(on) ? axis : heldAtZero(axis, seen())))
}
export function withPlot(chart: Chart | Refusal<Wrong>, change: (plot: Plot) => Plot): Chart | Refusal<Wrong> {
  if (isRefusal(chart)) return chart
  const { spec } = chart,
    plot = change(spec.plot)
  return plot === spec.plot ? chart : makeChart({ ...spec, plot })
}
