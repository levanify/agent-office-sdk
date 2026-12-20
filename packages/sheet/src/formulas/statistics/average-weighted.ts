import { power } from '@office/core'
import { defineFunction } from '../../values/define-function.ts'
import { eachPair } from '../../values/samples.ts'
import { failures } from '../../values/value.ts'

function binaryParts(view: DataView, value: number) {
  view.setFloat64(0, Math.abs(value))
  const bits = view.getBigUint64(0), exponent = bits >> 52n
  const magnitude = exponent === 0n ? bits : (bits & 0xfffffffffffffn) + (1n << 52n)
  return { significand: value < 0 ? -magnitude : magnitude, shift: exponent === 0n ? 0n : exponent - 1n }
}

function roundedMean(products: bigint, weights: bigint) {
  const size = products < 0n ? -products : products
  const shift = Math.max(0, (size / weights).toString(2).length - 53)
  const divisor = weights << BigInt(shift)
  const whole = size / divisor, twiceRemainder = (size % divisor) * 2n
  const roundUp = twiceRemainder > divisor || (twiceRemainder === divisor && whole % 2n === 1n)
  const mean = Number(roundUp ? whole + 1n : whole) * power(2, shift - 1074)
  return products < 0n ? -mean : mean
}

export const averageWeighted = defineFunction({
  name: 'AVERAGE.WEIGHTED', takes: [], again: ['array', 'array'], errors: 'passed',
  calculate: (desk, pairs) => {
    const view = new DataView(new ArrayBuffer(8))
    const totals = { products: 0n, weights: 0n, negative: false }
    for (const [values, factors] of pairs) {
      if (values.rows !== factors.rows || values.columns !== factors.columns) return failures.missing
      const problem = eachPair(desk, values, factors, (value, factor) => {
        if (factor < 0) totals.negative = true
        if (factor <= 0) return
        const x = binaryParts(view, value), w = binaryParts(view, factor)
        totals.weights += w.significand << w.shift
        totals.products += (x.significand * w.significand) << (x.shift + w.shift)
      })
      if (problem !== undefined) return problem
    }
    if (totals.negative) return failures.number
    return totals.weights === 0n ? failures.zero : roundedMean(totals.products, totals.weights)
  },
})
