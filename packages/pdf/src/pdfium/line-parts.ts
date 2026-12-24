const solid = (text: string): readonly string[] => Array.from(text.replaceAll(/\s/gu, ''))

export interface LinePart {
  readonly from: number
  readonly to: number
  readonly text: string
}

function afterSolid(text: string, count: number): number {
  let seen = 0
  let at = 0
  for (const letter of text) {
    if (seen === count) return at
    if (letter.trim() !== '') seen++
    at += letter.length
  }
  return at
}

export function changedPart(pieces: readonly string[], next: string): LinePart {
  const all = { from: 0, to: pieces.length, text: next }
  const before = pieces.flatMap(solid)
  const after = solid(next)
  let head = 0
  while (head < before.length && head < after.length && before[head] === after[head]) head++
  if (head === before.length && head === after.length) return all
  let tail = 0
  while (
    tail < before.length - head &&
    tail < after.length - head &&
    before[before.length - 1 - tail] === after[after.length - 1 - tail]
  )
    tail++
  let from = 0
  let first = 0
  for (const [i, piece] of pieces.entries()) {
    const count = solid(piece).length
    if (first + count > head) break
    first += count
    from = i + 1
  }
  let to = pieces.length
  let last = 0
  for (let i = pieces.length - 1; i >= from; i--) {
    const count = solid(pieces[i] ?? '').length
    if (last + count > tail) break
    last += count
    to = i
  }
  while (from > 0 && (from === to || (pieces[from] ?? '').trim() === '')) {
    from--
    first -= solid(pieces[from] ?? '').length
  }
  if (from === to) return all
  const text = next.slice(afterSolid(next, first), afterSolid(next, after.length - last))
  return { from, to, text }
}
