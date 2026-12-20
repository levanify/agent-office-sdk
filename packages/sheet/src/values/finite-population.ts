import { exponent, logarithm } from '@office/core'
import { logBinomialMass } from './binomial.ts'
import type { Desk } from './desk.ts'
import { failures } from './value.ts'

function logMass(k: number, draws: number, successes: number, total: number) {
  const p = draws / total, q = (total - draws) / total
  return logBinomialMass(successes, k, p, q) + logBinomialMass(total - successes, draws - k, p, q) - logBinomialMass(total, draws, p, q)
}

function lowerTail(desk: Desk, k: number, draws: number, successes: number, total: number) {
  const available = total - successes, minimum = Math.max(0, draws - available)
  let term = 1, sum = 1
  for (let i = k; i > minimum; i--) {
    if (k - i >= 100_000) return failures.number
    desk.spend(1)
    term *= (i * (available - (draws - i))) / ((successes - i + 1) * (draws - i + 1))
    sum += term
    if (term <= sum * Number.EPSILON) break
  }
  return exponent(logMass(k, draws, successes, total) + logarithm(sum))
}

export function finitePopulation(desk: Desk, observed: number, sample: number, marked: number, population: number, cumulative = false) {
  const k = Math.trunc(observed), draws = Math.trunc(sample), successes = Math.trunc(marked), total = Math.trunc(population)
  if (!Number.isSafeInteger(total) || draws < 1 || draws > total || successes < 1 || successes > total) return failures.number
  const low = Math.max(0, draws - (total - successes)), high = Math.min(draws, successes)
  if (observed < 0 || k < low || k > high) return failures.number
  if (low === high || (cumulative && k === high)) return 1
  if (!cumulative) return exponent(logMass(k, draws, successes, total))
  if (k < draws * (successes / total)) return lowerTail(desk, k, draws, successes, total)
  const other = lowerTail(desk, draws - k - 1, draws, total - successes, total)
  return typeof other === 'number' ? 1 - other : other
}
