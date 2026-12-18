import type { Element } from '@office/ooxml'
import { runsOf } from '../model/text-body.ts'

export interface Letter { readonly text: string; readonly whole: string | undefined; readonly run: Element; readonly isBreak: boolean; readonly mark: string | undefined }
export const markOfRun = (run: Element): string | undefined => (run.name === 'a:fld' && run.attributes['type'] === 'office-link' ? `t_${(run.attributes['id'] ?? '').replace(/[^0-9a-fA-F]/g, '').toLowerCase()}` : undefined)
export function lettersOf(paragraph: Element | undefined, staysWhole: (mark: string) => boolean): readonly Letter[] {
  return (paragraph === undefined ? [] : runsOf(paragraph)).flatMap(({ kind, element: run, text }): readonly Letter[] => {
    const mark = markOfRun(run), apart = (whole: string | undefined): readonly Letter[] => Array.from(text, (letter) => ({ text: letter, whole, run, isBreak: false, mark }))
    if (kind === 'break') return [{ text, whole: undefined, run, isBreak: true, mark: undefined }]
    if (kind === 'run' || mark !== undefined && !staysWhole(mark)) return apart(undefined)
    return [{ text, whole: mark === undefined ? `field ${(run.attributes['type'] ?? '').replace(/(?<!\d)\d+$/, '')}` : `link ${mark} ${text}`, run, isBreak: false, mark }]
  })
}
const isWord = (l: Letter | undefined): boolean => l !== undefined && l.whole === undefined && /^[\p{L}\p{N}\p{M}]$/u.test(l.text)
interface Token { readonly from: number; readonly to: number; readonly says: string }
function tokensIn(letters: readonly Letter[]): readonly Token[] {
  const tokens: Token[] = []
  for (let from = 0; from < letters.length;) {
    let to = from + 1
    while (isWord(letters[from]) && isWord(letters[to])) to++
    tokens.push({ from, to, says: letters[from]?.whole ?? letters.slice(from, to).map((l) => l.text).join('') })
    from = to
  }
  return tokens
}
const largest = 4_000_000
function sameInOrder(old: readonly string[], now: readonly string[]): readonly (number | undefined)[] {
  const oldOf: (number | undefined)[] = now.map(() => undefined)
  let start = 0, end = 0
  while (start < old.length && start < now.length && old[start] === now[start]) { oldOf[start] = start; start++ }
  while (end < old.length - start && end < now.length - start && old[old.length - 1 - end] === now[now.length - 1 - end]) { oldOf[now.length - 1 - end] = old.length - 1 - end; end++ }
  const rows = old.length - start - end, columns = now.length - start - end, wide = columns + 1
  if (rows === 0 || columns === 0 || rows * columns > largest) return oldOf
  const best = new Uint32Array((rows + 1) * wide), same = (i: number, j: number): boolean => old[start + i] === now[start + j]
  for (let i = rows - 1; i >= 0; i--) for (let j = columns - 1; j >= 0; j--) best[i * wide + j] = same(i, j) ? (best[(i + 1) * wide + j + 1] ?? 0) + 1 : Math.max(best[(i + 1) * wide + j] ?? 0, best[i * wide + j + 1] ?? 0)
  for (let i = 0, j = 0; i < rows && j < columns;) {
    if (same(i, j)) { oldOf[start + j] = start + i; i++; j++ }
    else if ((best[(i + 1) * wide + j] ?? 0) >= (best[i * wide + j + 1] ?? 0)) i++
    else j++
  }
  return oldOf
}
const sameLetter = (a: Letter | undefined, b: Letter | undefined): boolean => a !== undefined && b !== undefined && a.whole === b.whole && (a.whole !== undefined || a.text === b.text && a.isBreak === b.isBreak)
export function matchedLetters(old: readonly Letter[], now: readonly Letter[]): readonly (number | undefined)[] {
  const before = tokensIn(old), after = tokensIn(now), pairs = sameInOrder(before.map((t) => t.says), after.map((t) => t.says)), oldOf: (number | undefined)[] = now.map(() => undefined)
  let i = 0, j = 0
  const between = (toOld: number, toNow: number): void => {
    while (i < toOld && j < toNow && sameLetter(old[i], now[j])) oldOf[j++] = i++
    for (let a = toOld - 1, b = toNow - 1; a >= i && b >= j && sameLetter(old[a], now[b]); a--, b--) oldOf[b] = a
  }
  for (const [at, token] of after.entries()) {
    const was = before[pairs[at] ?? -1]
    if (was === undefined) continue
    between(was.from, token.from)
    for (let n = 0; n < token.to - token.from; n++) oldOf[token.from + n] = was.from + n
    i = was.to
    j = token.to
  }
  between(old.length, now.length)
  return oldOf
}
