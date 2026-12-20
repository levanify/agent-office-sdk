import type { Plot, SlicePin } from './chart-spec.ts'

type Round = Extract<Plot, { readonly kind: 'pie' | 'rings' }>
export const quadrants = [0, 90, 180, 270] as const
export function sliceAngle(plot: Round, pin: SlicePin): number | undefined {
  const line = plot.kind === 'pie' ? plot.shown : plot.series.find((s) => s.number === pin.series)
  const row = plot.rows.keys.indexOf(pin.key)
  if (line?.number !== pin.series || row < 0) return undefined
  let sum = 0, through = 0
  for (const [i, v] of line.values.values.entries()) {
    if (typeof v !== 'number') continue
    sum += Math.abs(v)
    if (i <= row) through = sum
  }
  const selected = line.values.values[row]
  return typeof selected === 'number' && selected !== 0 && Number.isFinite(sum) ? (pin.endAt + 360 - through / sum * 360) % 360 : undefined
}

export function aligned(plot: Round): Round {
  if (plot.pin === undefined) return plot
  const angle = sliceAngle(plot, plot.pin)
  return angle === undefined ? { ...plot, pin: undefined } : { ...plot, turned: Math.round(angle) % 360 }
}
