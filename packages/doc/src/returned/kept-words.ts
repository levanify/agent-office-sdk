const largest = 6_000_000
export type Kept = readonly (readonly [number, number])[]
const weightOf = (key: string): number => (/^[\p{L}\p{N}]/u.test(key) ? 2 + key.length : /^\s*$/.test(key) ? 0.1 : 1)

export function keptIn(old: readonly string[], now: readonly string[]): Kept {
  const out: (readonly [number, number])[] = []
  let start = 0, oldEnd = old.length, nowEnd = now.length
  while (start < oldEnd && start < nowEnd && old[start] === now[start]) { out.push([start, start]); start++ }
  while (oldEnd > start && nowEnd > start && old[oldEnd - 1] === now[nowEnd - 1]) { oldEnd--; nowEnd-- }
  const high = oldEnd - start, wide = nowEnd - start + 1
  if (high > 0 && wide > 1 && high * wide <= largest) {
    const best = new Float32Array((high + 1) * wide), weights = Array.from({ length: high }, (_, i) => weightOf(old[start + i] ?? ''))
    for (let i = high - 1; i >= 0; i--) for (let j = wide - 2; j >= 0; j--) best[i * wide + j] = Math.max(best[(i + 1) * wide + j] ?? 0, best[i * wide + j + 1] ?? 0, old[start + i] === now[start + j] ? (weights[i] ?? 0) + (best[(i + 1) * wide + j + 1] ?? 0) : 0)
    for (let i = 0, j = 0; i < high && j < wide - 1;) {
      const here = best[i * wide + j] ?? 0
      if (old[start + i] === now[start + j] && Math.abs(here - (weights[i] ?? 0) - (best[(i + 1) * wide + j + 1] ?? 0)) < 1e-3) { out.push([start + i, start + j]); i++; j++ } else if ((best[(i + 1) * wide + j] ?? 0) >= here - 1e-6) i++
      else j++
    }
  }
  for (let i = oldEnd, j = nowEnd; i < old.length; i++, j++) out.push([i, j])
  return out
}
