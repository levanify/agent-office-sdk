import { likeness } from '@office/core'

export interface LinePair { readonly before: number | undefined; readonly like: number }
const mostCompared = 90_000, alike = 0.3
const wordsIn = (line: string): readonly string[] => line.match(/[\p{L}\p{N}]+/gu) ?? []

function inOrder(before: readonly string[], after: readonly string[]): readonly (number | undefined)[] {
  const rows = before.length, columns = after.length
  if (rows * columns > mostCompared) return after.map((_, j) => (j < rows ? j : undefined))
  const old = before.map(wordsIn), now = after.map(wordsIn), width = columns + 1, best = new Float64Array((rows + 1) * width)
  const worth = (i: number, j: number): number => { if (before[i] === after[j]) return before[i] === '' ? 0.2 : 2; const like = likeness(old[i] ?? [], now[j] ?? []); return like >= alike && (old[i]?.length ?? 0) > 0 ? like : 0 }
  const at = (i: number, j: number): number => best[i * width + j] ?? 0
  for (let i = rows - 1; i >= 0; i--) for (let j = columns - 1; j >= 0; j--) { const here = worth(i, j); best[i * width + j] = Math.max(at(i + 1, j), at(i, j + 1), here === 0 ? 0 : here + at(i + 1, j + 1)) }
  const found: (number | undefined)[] = after.map(() => undefined)
  for (let i = 0, j = 0; i < rows && j < columns;) {
    const here = worth(i, j)
    if (here > 0 && at(i, j) === here + at(i + 1, j + 1)) { found[j] = i; i++; j++ } else if (at(i, j) === at(i + 1, j)) i++
    else j++
  }
  return found
}
export function linePairs(before: readonly string[], after: readonly string[]): readonly LinePair[] {
  let first = 0, last = 0
  while (first < before.length && first < after.length && before[first] === after[first]) first++
  while (last < before.length - first && last < after.length - first && before[before.length - 1 - last] === after[after.length - 1 - last]) last++
  const middle = inOrder(before.slice(first, before.length - last), after.slice(first, after.length - last)), sure = after.map((_, j) => (j < first ? j : j >= after.length - last ? j - after.length + before.length : middle[j - first] === undefined ? undefined : first + (middle[j - first] ?? 0)))
  let free = 0
  return sure.map((known, j) => {
    const next = sure.slice(j).find((i) => i !== undefined) ?? before.length, pair = known ?? (free < next ? free : undefined)
    if (pair !== undefined) free = pair + 1
    return { before: pair, like: Math.min(before.length - 1, Math.max(0, pair ?? free - 1)) }
  })
}
