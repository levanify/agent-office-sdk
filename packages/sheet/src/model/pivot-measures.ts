import type { Scalar } from './cell.ts'
import type { Pivot } from './sheet-parts.ts'

type Grid = readonly (readonly Scalar[])[]
type Display = Pivot['showAs']
export const measureTitles = {
  value: 'Value',
  rank: 'Rank in column',
  runningTotal: 'Running total across columns',
  shareOfRow: 'Share of row',
  shareOfColumn: 'Share of column',
  shareOfTotal: 'Share of total',
} as const
export class PivotSum {
  #total = 0
  #correction = 0
  include(amount: number): void {
    const next = this.#total + amount
    this.#correction +=
      Math.abs(this.#total) >= Math.abs(amount) ? this.#total - next + amount : amount - next + this.#total
    this.#total = next
  }
  get total(): number {
    return this.#total + this.#correction
  }
}

function fraction(numerator: Scalar, base: Scalar): Scalar {
  if (typeof numerator !== 'number') return numerator
  if (base === null || base === 0) return { error: '#DIV/0!' }
  if (typeof base !== 'number') return base
  const value = numerator / base
  return Number.isFinite(value) ? value : { error: '#NUM!' }
}

function ranksOf(lines: Grid, column: number): ReadonlyMap<number, number> {
  const sorted = lines
    .slice(0, -1)
    .map((row) => row[column])
    .filter((x) => typeof x === 'number')
    .sort((a, b) => b - a)
  const ranks = new Map<number, number>()
  sorted.forEach((number, i) => {
    if (!ranks.has(number)) ranks.set(number, i + 1)
  })
  return ranks
}

export function projected(lines: Grid, show: Display): Grid {
  if (show === undefined || show === 'value') return lines
  const totals = lines.at(-1) ?? [],
    ranks = show === 'rank' ? totals.map((_, index) => ranksOf(lines, index)) : []
  return lines.map((line, row) => {
    const running = new PivotSum()
    let cumulative: Scalar = null
    return line.map((value, column): Scalar => {
      if (show === 'rank')
        return row === lines.length - 1 ? null : typeof value === 'number' ? (ranks[column]?.get(value) ?? null) : value
      if (show === 'runningTotal') {
        if (column === line.length - 1) return value
        if (value === null || (typeof cumulative === 'object' && cumulative !== null)) return cumulative
        if (typeof value !== 'number') {
          cumulative = value
          return cumulative
        }
        running.include(value)
        const sum = running.total
        cumulative = Number.isFinite(sum) ? sum : { error: '#NUM!' }
        return cumulative
      }
      const base = show === 'shareOfTotal' ? totals.at(-1) : show === 'shareOfColumn' ? totals[column] : line.at(-1)
      return fraction(value, base ?? null)
    })
  })
}
