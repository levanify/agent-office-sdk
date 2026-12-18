import { keptIn } from './kept-words.ts'

export interface WordChange { readonly from: number; readonly to: number; readonly text: string }
export interface Wording { readonly text: string; readonly changes: readonly WordChange[] }
interface Replaced { readonly from: number; readonly to: number; readonly words: readonly string[] }

const mostWords = 4_000
const wordsOf = (text: string): readonly string[] => text.match(/\p{N}[\p{N}.,]*|\p{Script=Han}|\p{Script=Hiragana}|\p{Script=Katakana}|\p{Script=Thai}|[\p{L}\p{M}'’]+|\s+|[^]/gu) ?? []
const lengthOf = (words: readonly string[]): number => words.reduce((sum, word) => sum + word.length, 0)
const holdsNumber = (words: readonly string[]): boolean => words.some((word) => /\p{N}/u.test(word))

function replacedIn(before: readonly string[], after: readonly string[]): readonly Replaced[] {
  const out: Replaced[] = []
  let i = 0, j = 0
  for (const [a, b] of [...keptIn(before, after), [before.length, after.length] as const]) {
    if (a > i || b > j) {
      const last = out.at(-1), words = after.slice(j, b), between = last === undefined ? undefined : before.slice(last.to, i)
      if (last !== undefined && between?.every((word) => word.trim() === '') === true) out[out.length - 1] = { from: last.from, to: a, words: [...last.words, ...between, ...words] }
      else out.push({ from: i, to: a, words })
    }
    i = a + 1
    j = b + 1
  }
  return out
}
const isSame = (a: Replaced, b: Replaced): boolean => a.from === b.from && a.to === b.to && a.words.join('') === b.words.join('')
export function wordingOfBoth(before: string, main: string, draft: string): Wording | undefined {
  const old = wordsOf(before), [ours, theirs] = [wordsOf(main), wordsOf(draft)]
  if (Math.max(old.length, ours.length, theirs.length) > mostWords) return undefined
  const here = replacedIn(old, ours), there = replacedIn(old, theirs).filter((t) => !here.some((h) => isSame(h, t))), hasNumber = (all: readonly Replaced[]): boolean => all.some((r) => holdsNumber([...old.slice(r.from, r.to), ...r.words]))
  if (there.some((t) => here.some((h) => h.from <= t.to && t.from <= h.to)) || (hasNumber(here) && hasNumber(there))) return undefined
  const changes = there.map(({ from, to, words }): WordChange => {
    const moved = here.filter((h) => h.to <= from).reduce((sum, h) => sum + lengthOf(h.words) - lengthOf(old.slice(h.from, h.to)), 0), start = lengthOf(old.slice(0, from)) + moved
    return { from: start, to: start + lengthOf(old.slice(from, to)), text: words.join('') }
  }).reverse()
  return { text: changes.reduce((text, c) => text.slice(0, c.from) + c.text + text.slice(c.to), main), changes }
}
export const wordChanges = (before: string, after: string): readonly WordChange[] => wordingOfBoth(before, before, after)?.changes ?? []
