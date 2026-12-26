import type { Scalar } from '../model/cell.ts'
import { leftover } from '../values/comparing.ts'

export function sized(size: number): Scalar[] {
  const all: Scalar[] = []
  all.length = size
  return all
}
const factor = (value: Scalar | undefined): number =>
  typeof value === 'number' ? value : value === true ? 1 : value === false ? 0 : Number.NaN

function multiplied(xs: readonly Scalar[], ys: readonly Scalar[]): Scalar[] | undefined {
  const size = xs.length,
    found = sized(size)
  for (let i = 0; i < size; i++) {
    const x = xs[i],
      y = ys[i],
      product = (typeof x === 'number' ? x : factor(x)) * (typeof y === 'number' ? y : factor(y))
    if (product - product !== 0) return undefined
    found[i] = product
  }
  return found
}
function alike(xs: readonly Scalar[], y: number): Scalar[] | undefined {
  const size = xs.length,
    found = sized(size)
  for (let i = 0; i < size; i++) {
    const x = xs[i]
    if (typeof x !== 'number') return undefined
    found[i] = x === y || leftover(x, y, x - y) === 0
  }
  return found
}
export function together(by: string, xs: readonly Scalar[], ys: readonly Scalar[]): Scalar[] | undefined {
  if (by.startsWith('*') && xs.length === ys.length) return multiplied(xs, ys)
  const [y] = ys
  return by.startsWith('=') && ys.length === 1 && typeof y === 'number' ? alike(xs, y) : undefined
}
