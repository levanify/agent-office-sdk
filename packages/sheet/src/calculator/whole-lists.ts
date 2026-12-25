import type { Scalar } from '../model/cell.ts'
import { leftover } from '../values/comparing.ts'

const factor = (value: Scalar | undefined): number =>
  typeof value === 'number' ? value : value === true ? 1 : value === false ? 0 : Number.NaN

function multiplied(xs: readonly Scalar[], ys: readonly Scalar[]): Scalar[] | undefined {
  const found: Scalar[] = []
  for (let i = 0; i < xs.length; i++) {
    const product = factor(xs[i]) * factor(ys[i])
    if (!Number.isFinite(product)) return undefined
    found.push(product)
  }
  return found
}
function alike(xs: readonly Scalar[], y: number): Scalar[] | undefined {
  const found: Scalar[] = []
  for (const x of xs) {
    if (typeof x !== 'number') return undefined
    found.push(x === y || leftover(x, y, x - y) === 0)
  }
  return found
}
export function together(by: string, xs: readonly Scalar[], ys: readonly Scalar[]): Scalar[] | undefined {
  if (by.startsWith('*') && xs.length === ys.length) return multiplied(xs, ys)
  const [y] = ys
  return by.startsWith('=') && ys.length === 1 && typeof y === 'number' ? alike(xs, y) : undefined
}
