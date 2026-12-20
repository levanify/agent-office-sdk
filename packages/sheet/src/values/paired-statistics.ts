import type { ErrorValue } from '../model/cell.ts'
import type { Desk } from './desk.ts'
import { eachPair, sampleCenter } from './samples.ts'
import { failures, type Block } from './value.ts'

type Statistic = 'covariance' | 'sample covariance' | 'correlation' | 'pearson' | 'determination' | 'slope' | 'standard error' | { readonly at: number }

export function pairedStatistic(desk: Desk, xs: Block, ys: Block, measure: Statistic): number | ErrorValue {
  const left: number[] = [], right: number[] = []
  const problem = eachPair(desk, xs, ys, (x, y) => { left.push(x); right.push(y) })
  if (problem !== undefined) return problem
  const count = left.length
  if (count === 0) return measure === 'pearson' ? failures.missing : failures.zero
  const x = sampleCenter(left), y = sampleCenter(right)
  let xx = 0, yy = 0, xy = 0
  for (const [i, value] of left.entries()) {
    const a = (value - x.origin) / x.scale - x.middle
    const b = ((right[i] ?? 0) - y.origin) / y.scale - y.middle
    xx += a * a
    yy += b * b
    xy += a * b
    left[i] = a
    right[i] = b
  }
  if (measure === 'covariance' || measure === 'sample covariance') {
    const divisor = measure === 'covariance' ? count : count - 1
    if (divisor === 0) return failures.zero
    return (xy / divisor * Math.max(x.scale, y.scale)) * Math.min(x.scale, y.scale)
  }
  if (xx === 0) return failures.zero
  if (measure === 'correlation' || measure === 'pearson' || measure === 'determination') {
    if (yy === 0) return failures.zero
    const correlation = xy / Math.sqrt(xx * yy)
    return measure === 'determination' ? correlation * correlation : correlation
  }
  const slope = xy / xx
  if (measure === 'slope') {
    const change = slope * y.scale
    return Number.isFinite(change) ? change / x.scale : slope * (y.scale / x.scale)
  }
  if (measure === 'standard error') {
    if (count < 3) return failures.zero
    let squared = 0
    for (const [i, a] of left.entries()) {
      const residual = (right[i] ?? 0) - slope * a
      squared += residual * residual
    }
    return y.scale * Math.sqrt(squared / (count - 2))
  }
  const difference = measure.at - x.origin
  const position = Number.isFinite(difference) ? difference / x.scale : measure.at / x.scale - x.origin / x.scale
  const prediction = y.middle + slope * (position - x.middle)
  const change = y.scale * prediction
  return Number.isFinite(change) ? y.origin + change : y.scale * (y.origin / y.scale + prediction)
}
