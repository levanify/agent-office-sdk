import { compensatedSum } from './compensated-sum.ts'
import { sampleCenter, type Numbers } from './samples.ts'

export function sampleSpread(numbers: Numbers) {
  const { origin, scale, middle } = sampleCenter(numbers)
  const squares = compensatedSum(numbers, (x) => {
    const d = (x - origin) / scale - middle
    return d * d
  })
  return { origin, scale, middle, squares }
}
