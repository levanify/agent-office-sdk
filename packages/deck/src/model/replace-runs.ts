import { signAround } from '@office/draw'

const partsOf = (text: string): readonly string[] => text.match(/\s+|\S+/gu) ?? []

export function replacementRuns(selected: readonly string[], replacement: string): readonly string[] {
  const text = selected.join('')
  const before = partsOf(text),
    after = partsOf(replacement)
  const matched = before.length === after.length && /^\s/.test(text) === /^\s/.test(replacement)
  let old = 0,
    next = 0,
    word = 0,
    left = 0,
    right = 0
  return selected.map((part, index) => {
    old += part.length
    const start = next
    if (index === selected.length - 1) return replacement.slice(start)
    while (matched && word + 1 < before.length && left + (before[word]?.length ?? 0) < old) {
      left += before[word]?.length ?? 0
      right += after[word]?.length ?? 0
      word++
    }
    const oldLength = matched ? (before[word]?.length ?? 1) : text.length
    const newLength = matched ? (after[word]?.length ?? 0) : replacement.length
    const boundary = right + Math.ceil(((old - left) * newLength) / oldLength)
    if (boundary > start) next = signAround(replacement, boundary).to
    return replacement.slice(start, next)
  })
}
