import { exponent, logarithm } from '@office/core'
import { betaArea, logBetaKernel } from './beta-probability.ts'
import type { Desk } from './desk.ts'
import { logOnePlus } from './hyperbolic.ts'
import { complement } from './probability-complement.ts'
import { failures } from './value.ts'

function mass(n: number, k: number, p: number, q: number) {
  if (k === 0) return exponent(n * (p < 0.5 ? logOnePlus(-p) : logarithm(q)))
  if (k === n) return exponent(n * (q < 0.5 ? logOnePlus(-q) : logarithm(p)))
  return exponent(logBetaKernel(k, n - k, p, q) + logarithm(n / k / (n - k)))
}

export function binomialInterval(desk: Desk, trials: number, p: number, first: number, last = first) {
  const n = Math.trunc(trials), low = Math.trunc(first), high = Math.trunc(last)
  if (trials < 0 || !Number.isSafeInteger(n) || p < 0 || p > 1 || first < 0 || last < 0 || high > n || low > high) return failures.number
  if (low === 0 && high === n) return 1
  if (p === 0) return low === 0 ? 1 : 0
  if (p === 1) return high === n ? 1 : 0
  const q = p > 0.5 ? complement(p) : 1 - p
  if (low === high) return mass(n, low, p, q)
  if (low === 0) return betaArea(desk, n - high, high + 1, q, p)
  if (high === n) return betaArea(desk, low, n - low + 1, p, q)
  if (high - low < 64) {
    let sum = 0
    for (let k = low; k <= high; k++) {
      desk.spend(1)
      sum += mass(n, k, p, q)
    }
    return Math.min(1, sum)
  }
  const upper = low > n * p
  const total = upper ? betaArea(desk, low, n - low + 1, p, q) : betaArea(desk, n - high, high + 1, q, p)
  if (typeof total !== 'number') return total
  const beyond = upper ? betaArea(desk, high + 1, n - high, p, q) : betaArea(desk, n - low + 1, low, q, p)
  return typeof beyond === 'number' ? Math.max(0, total - beyond) : beyond
}

export function binomialProbability(desk: Desk, successes: number, trials: number, p: number, cumulative: boolean) {
  return binomialInterval(desk, trials, p, cumulative ? 0 : successes, successes)
}
