import { exponent, logarithm } from '@office/core'
import { betaArea, logBetaKernel } from './beta-probability.ts'
import type { Desk } from './desk.ts'
import { logOnePlus } from './hyperbolic.ts'
import { complement } from './probability-complement.ts'
import { failures } from './value.ts'

export function logBinomialMass(n: number, k: number, p: number, q: number) {
  if (k === 0) return n * (p < 0.5 ? logOnePlus(-p) : logarithm(q))
  if (k === n) return n * (q < 0.5 ? logOnePlus(-q) : logarithm(p))
  return logBetaKernel(k, n - k, p, q) + logarithm(n / k / (n - k))
}

function mass(n: number, k: number, p: number, q: number) {
  return exponent(logBinomialMass(n, k, p, q))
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

function decimalRatio(value: number) {
  const [coefficient = '', power] = value.toExponential().split('e')
  const digits = coefficient.replace('.', '')
  return { top: BigInt(digits), bottom: BigInt('1' + '0'.repeat(digits.length - 1 - Number(power))) }
}

function exactThreshold(desk: Desk, n: number, p: number, area: number) {
  const { top, bottom } = p === 0.5 ? { top: 1n, bottom: 2n } : decimalRatio(p)
  const miss = bottom - top
  let mass = 1n, remaining: bigint
  if (p === 0.5) {
    const outcomes = Number(1n << BigInt(n))
    remaining = BigInt(Math.ceil(area * outcomes))
  } else {
    const rank = decimalRatio(area)
    mass = rank.bottom
    remaining = rank.top
    for (let i = 0; i < n; i++) {
      desk.spend(1)
      mass *= miss
      remaining *= bottom
    }
  }
  for (let k = 0; k < n; k++) {
    desk.spend(1)
    remaining -= mass
    if (remaining <= 0n) return k
    mass = mass * BigInt(n - k) * top / (BigInt(k + 1) * miss)
  }
  return n
}

export function binomialThreshold(desk: Desk, trials: number, p: number, area: number) {
  const n = Math.trunc(trials)
  if (trials < 0 || !Number.isSafeInteger(n) || p <= 0 || p >= 1 || area <= 0 || area >= 1) return failures.number
  if (n <= (p === 0.5 ? 1023 : 64)) return exactThreshold(desk, n, p, area)
  const upper = area > 0.5, target = upper ? complement(area) : area
  let low = 0, high = n
  while (low < high) {
    desk.spend(1)
    const middle = low + Math.floor((high - low) / 2)
    const tail = upper ? binomialInterval(desk, n, p, middle + 1, n) : binomialInterval(desk, n, p, 0, middle)
    if (typeof tail !== 'number') return tail
    if (upper ? tail <= target : tail >= target) high = middle
    else low = middle + 1
  }
  return low
}

export function negativeBinomial(desk: Desk, failureCount: number, successes: number, p: number, cumulative = false) {
  const f = Math.trunc(failureCount), r = Math.trunc(successes)
  if (failureCount < 0 || r < 1 || !Number.isSafeInteger(f) || !Number.isSafeInteger(r) || p < 0 || p > 1) return failures.number
  if (p === 0) return 0
  if (p === 1) return cumulative || f === 0 ? 1 : 0
  const q = p > 0.5 ? complement(p) : 1 - p
  if (f === 0) return mass(r, r, p, q)
  return cumulative ? betaArea(desk, r, f + 1, p, q) : exponent(logBetaKernel(r, f, p, q) - logarithm(f))
}
