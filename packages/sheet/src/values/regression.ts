import type { ErrorValue } from '../model/cell.ts'
import { Block, failures, isFailure } from './value.ts'
import { firstFailure, mean, total, type Numbers } from './samples.ts'

export type Layout = 'down' | 'across' | 'one'
export interface Points {
  readonly layout: Layout
  readonly ys: Numbers
  readonly variables: readonly Numbers[]
}
export interface Fit {
  readonly slopes: Numbers
  readonly intercept: number
  readonly slopeErrors: Numbers
  readonly interceptError: number
  readonly freedom: number
  readonly explained: number
  readonly unexplained: number
}
const negligible = 1e-14

function numbersOf(block: Block): Numbers | ErrorValue {
  const found: number[] = []
  for (const value of block.values) {
    if (typeof value !== 'number') return isFailure(value) ? value : failures.value
    found.push(value)
  }
  return found
}
export function variablesOf(block: Block, layout: Layout): readonly Numbers[] | ErrorValue {
  const all = numbersOf(block)
  if ('error' in all) return all
  if (layout === 'one') return [all]
  const { rows, columns } = block
  return layout === 'down'
    ? Array.from({ length: columns }, (_, c) => Array.from({ length: rows }, (_, r) => all[r * columns + c] ?? 0))
    : Array.from({ length: rows }, (_, r) => all.slice(r * columns, (r + 1) * columns))
}
export function pointsOf(known: Block, given: Block | undefined): Points | ErrorValue {
  const problem = firstFailure(known, ...(given === undefined ? [] : [given])),
    ys = numbersOf(known)
  if (problem !== undefined) return problem
  if ('error' in ys) return ys
  if (given === undefined) return { layout: 'one', ys, variables: [ys.map((_, i) => i + 1)] }
  const layout =
    given.rows === known.rows && given.columns === known.columns
      ? 'one'
      : known.columns === 1 && given.rows === known.rows
        ? 'down'
        : known.rows === 1 && given.columns === known.columns
          ? 'across'
          : undefined
  if (layout === undefined) return failures.reference
  const variables = variablesOf(given, layout)
  return 'error' in variables ? variables : { layout, ys, variables }
}
const dot = (a: Numbers, b: Numbers): number => {
  let sum = 0
  for (const [i, x] of a.entries()) sum += x * (b[i] ?? 0)
  return sum
}
const without = (from: Numbers, direction: Numbers, amount: number): Numbers =>
  from.map((x, i) => x - amount * (direction[i] ?? 0))

export function fitLine(ys: Numbers, variables: readonly Numbers[], through: 'anywhere' | 'zero'): Fit {
  const centre = (list: Numbers): number => (through === 'zero' ? 0 : mean(list)),
    middleY = centre(ys),
    middles = variables.map(centre)
  const target = ys.map((y) => y - middleY),
    columns = variables.map((x, i) => x.map((v) => v - (middles[i] ?? 0)))
  const [x] = columns
  if (columns.length === 1 && x !== undefined && dot(x, x) > 0) {
    const xx = dot(x, x),
      slope = dot(x, target) / xx,
      residual = without(target, x, slope)
    const freedom = ys.length - (through === 'zero' ? 1 : 2),
      unexplained = dot(residual, residual),
      noise = freedom > 0 ? unexplained / freedom : 0,
      middleX = middles[0] ?? 0
    return {
      slopes: [slope],
      intercept: middleY - slope * middleX,
      explained: slope * slope * xx,
      unexplained,
      freedom,
      slopeErrors: [Math.sqrt(noise / xx)],
      interceptError: Math.sqrt(noise * (1 / ys.length + (middleX * middleX) / xx)),
    }
  }
  const directions: {
    readonly at: number
    readonly unit: Numbers
    readonly share: ReadonlyMap<number, number>
    readonly amount: number
  }[] = []
  let rest: Numbers = target,
    open: readonly {
      readonly at: number
      readonly left: Numbers
      readonly size: number
      readonly share: ReadonlyMap<number, number>
    }[] = columns.map((column, at) => ({
      at,
      left: column,
      size: Math.sqrt(dot(column, column)),
      share: new Map<number, number>(),
    }))
  while (open.length > 0) {
    const longest = open.reduce((best, c) => (dot(c.left, c.left) > dot(best.left, best.left) ? c : best)),
      length = Math.sqrt(dot(longest.left, longest.left))
    if (length <= longest.size * negligible * Math.sqrt(ys.length) || length === 0) break
    const unit = longest.left.map((v) => v / length),
      amount = dot(rest, unit)
    rest = without(rest, unit, amount)
    directions.push({ at: longest.at, unit, share: new Map([...longest.share, [longest.at, length]]), amount })
    open = open
      .filter((c) => c !== longest)
      .map((c) => {
        const part = dot(c.left, unit),
          once = without(c.left, unit, part),
          more = dot(once, unit)
        return { ...c, left: without(once, unit, more), share: new Map([...c.share, [longest.at, part + more]]) }
      })
  }
  const solve = (amounts: readonly number[]): Numbers => {
    const found = variables.map(() => 0)
    for (let i = directions.length - 1; i >= 0; i--) {
      const d = directions[i]
      if (d === undefined) continue
      let left = amounts[i] ?? 0
      for (const later of directions.slice(i + 1)) left -= (later.share.get(d.at) ?? 0) * (found[later.at] ?? 0)
      found[d.at] = left / (d.share.get(d.at) ?? 1)
    }
    return found
  }
  const slopes = solve(directions.map((d) => d.amount)),
    freedom = ys.length - directions.length - (through === 'zero' ? 0 : 1),
    unexplained = dot(rest, rest)
  const inverse = directions.map((_, i) => solve(directions.map((_, j) => (i === j ? 1 : 0)))),
    noise = freedom > 0 ? unexplained / freedom : 0
  const spreadOf = (weights: Numbers): number =>
    total(
      inverse.map((row) => {
        const part = dot(row, weights)
        return part * part
      }),
    )
  return {
    slopes,
    intercept: middleY - dot(slopes, middles),
    freedom,
    unexplained,
    explained: total(directions.map((d) => d.amount * d.amount)),
    slopeErrors: slopes.map((_, i) => Math.sqrt(noise * spreadOf(slopes.map((_, j) => (i === j ? 1 : 0))))),
    interceptError: Math.sqrt(noise * (1 / ys.length + spreadOf(middles))),
  }
}
const leastNormal = Number.MIN_VALUE / Number.EPSILON
function predictionUnit(sample: Numbers): number {
  const largest = sample.reduce((size, value) => Math.max(size, Math.abs(value)), 0)
  const square = largest * largest
  return largest > 0 && (!Number.isFinite(square * sample.length) || square < leastNormal) ? largest : 1
}
export function valuesOnLine(
  known: Block,
  given: Block | undefined,
  wanted: Block | undefined,
  through: 'anywhere' | 'zero',
  shape: { readonly read: (y: number) => number; readonly show: (y: number) => number },
): Block | ErrorValue {
  const points = pointsOf(known, given)
  if ('error' in points) return points
  const ys = points.ys.map(shape.read),
    at = wanted ?? given ?? new Block(known.rows, known.columns, points.variables[0] ?? [])
  if (ys.some((y) => !Number.isFinite(y))) return failures.number
  const { layout } = points,
    sameCount = layout === 'one' || points.variables.length === (layout === 'down' ? at.columns : at.rows)
  if (!sameCount) return failures.reference
  const fresh = variablesOf(at, layout)
  if ('error' in fresh) return fresh
  const [predictor] = points.variables
  const unitX = layout === 'one' && predictor !== undefined ? predictionUnit(predictor) : 1
  const unitY = predictionUnit(ys)
  const variables = unitX === 1 ? points.variables : points.variables.map((xs) => xs.map((x) => x / unitX))
  const { slopes, intercept } = fitLine(unitY === 1 ? ys : ys.map((y) => y / unitY), variables, through)
  const results = (fresh[0] ?? []).map((x, i) => {
    if (unitX !== 1) {
      const slope = slopes[0] ?? 0,
        position = x / unitX
      if (slope === 0) return shape.show(unitY * intercept)
      if (!Number.isFinite(position) || (x !== 0 && Math.abs(position) < leastNormal))
        return shape.show(unitY * intercept + slope * (unitY / unitX) * x)
      return shape.show(unitY * (intercept + slope * position))
    }
    return shape.show(unitY * slopes.reduce((sum, m, v) => sum + m * (fresh[v]?.[i] ?? 0), intercept))
  })
  return new Block(layout === 'across' ? 1 : at.rows, layout === 'down' ? 1 : at.columns, results)
}
