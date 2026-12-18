export function inPlace(order: readonly number[]): ReadonlySet<number> {
  const ends: number[] = [], before: number[] = []
  for (const [i, value] of order.entries()) {
    let low = 0, high = ends.length
    while (low < high) { const middle = (low + high) >> 1; if ((order[ends[middle] ?? 0] ?? 0) < value) low = middle + 1; else high = middle }
    before.push(ends[low - 1] ?? -1)
    ends[low] = i
  }
  const out = new Set<number>()
  for (let at = ends.at(-1) ?? -1; at >= 0; at = before[at] ?? -1) out.add(at)
  return out
}
