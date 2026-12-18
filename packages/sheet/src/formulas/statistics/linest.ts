import type { Scalar } from '../../model/cell.ts'
import { defineFunction } from '../../values/define-function.ts'
import { fitLine, pointsOf } from '../../values/regression.ts'
import { Block, failures } from '../../values/value.ts'

export const linest = defineFunction({
  name: 'LINEST', takes: ['array', 'array??', 'truth??', 'truth??'], gives: 'block', errors: 'passed',
  calculate: (_, ys, xs, free = true, details = false) => {
    const points = pointsOf(ys, xs)
    if ('error' in points) return points
    const fit = fitLine(points.ys, points.variables, free ? 'anywhere' : 'zero'), wide = fit.slopes.length + 1, line: readonly Scalar[] = [...fit.slopes.toReversed(), fit.intercept]
    if (!details) return new Block(1, wide, line)
    const { explained, unexplained, freedom } = fit, whole = explained + unexplained, used = points.ys.length - freedom - (free ? 1 : 0)
    const row = (...first: readonly Scalar[]): readonly Scalar[] => Array.from({ length: wide }, (_, i) => first[i] ?? failures.missing)
    const deviation = freedom > 0 ? Math.sqrt(unexplained / freedom) : 0, strength = freedom > 0 && unexplained > 0 ? explained / used / (unexplained / freedom) : failures.number
    return new Block(5, wide, [
      ...line, ...fit.slopeErrors.toReversed(), free ? fit.interceptError : failures.missing,
      ...row(whole === 0 ? 1 : explained / whole, deviation), ...row(strength, freedom), ...row(explained, unexplained),
    ])
  },
})
