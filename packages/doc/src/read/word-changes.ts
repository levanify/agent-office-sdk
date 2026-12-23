export interface WordChange {
  readonly kind: 'same' | 'added' | 'removed'
  readonly text: string
}
export interface Hunk {
  readonly before: string
  readonly after: string
}
const wordsOf = (text: string): readonly string[] =>
  text.match(/(?:\p{Sc}?[\p{L}\p{N}]+(?:[.,'\u2019][\p{L}\p{N}]+)*%?|[^\s\p{L}\p{N}])\s*|\s+/gu) ?? []
const alike = (a: string | undefined, b: string | undefined): boolean => a?.trim() === b?.trim()
const mostSteps = 4_000_000

function kept(a: readonly string[], b: readonly string[]): readonly (readonly [number, number])[] {
  if (a.length * b.length > mostSteps || a.length === 0 || b.length === 0) return []
  const wide = b.length + 1,
    best = new Uint32Array((a.length + 1) * wide),
    at = (i: number, j: number): number => best[i * wide + j] ?? 0
  for (let i = a.length - 1; i >= 0; i--)
    for (let j = b.length - 1; j >= 0; j--)
      best[i * wide + j] = alike(a[i], b[j]) ? at(i + 1, j + 1) + 1 : Math.max(at(i + 1, j), at(i, j + 1))
  const out: (readonly [number, number])[] = []
  for (let i = 0, j = 0; i < a.length && j < b.length;)
    if (alike(a[i], b[j])) out.push([i++, j++])
    else if (at(i + 1, j) >= at(i, j + 1)) i++
    else j++
  return out
}
export function wordChanges(before: string, after: string): readonly WordChange[] {
  const a = wordsOf(before),
    b = wordsOf(after)
  let head = 0,
    tail = 0
  while (head < a.length && head < b.length && alike(a[head], b[head])) head++
  while (tail < a.length - head && tail < b.length - head && alike(a[a.length - 1 - tail], b[b.length - 1 - tail]))
    tail++
  const left = a.slice(head, a.length - tail),
    right = b.slice(head, b.length - tail),
    out: WordChange[] = []
  const say = (kind: WordChange['kind'], words: readonly string[]): void => {
    const text = words.join(''),
      last = out.at(-1)
    if (text !== '') {
      if (last?.kind === kind) out.splice(-1, 1, { kind, text: last.text + text })
      else out.push({ kind, text })
    }
  }
  say('same', b.slice(0, head))
  let i = 0,
    j = 0
  for (const [x, y] of [...kept(left, right), [left.length, right.length] as const]) {
    say('removed', left.slice(i, x))
    say('added', right.slice(j, y))
    say('same', right.slice(y, y + 1))
    i = x + 1
    j = y + 1
  }
  say('same', b.slice(b.length - tail))
  return out
}
export interface SharedWord {
  readonly before: number
  readonly after: number
  readonly length: number
}
export function sharedWords(before: string, after: string): readonly SharedWord[] {
  const out: SharedWord[] = []
  let old = 0,
    now = 0
  for (const { kind, text } of wordChanges(before, after)) {
    if (kind === 'removed') {
      old += text.length
      continue
    }
    if (kind === 'same')
      for (const found of text.matchAll(/\S+/gu)) {
        const at = before.indexOf(found[0], old)
        if (at < 0) continue
        out.push({ before: at, after: now + found.index, length: found[0].length })
        old = at + found[0].length
      }
    now += text.length
    if (kind === 'same') while (/\s/u.test(before[old] ?? '')) old++
  }
  return out
}
const around = 40
const startOf = (text: string): string => (text.length <= around ? text : `${text.slice(0, around)}...`),
  endOf = (text: string): string => (text.length <= around ? text : `...${text.slice(-around)}`)
export function hunksOf(before: string, after: string): readonly Hunk[] {
  const out: Hunk[] = [],
    all = wordChanges(before, after)
  let open: Hunk | undefined,
    lead = ''
  for (const [i, c] of all.entries()) {
    if (c.kind !== 'same') {
      open ??= { before: lead, after: lead }
      open = c.kind === 'removed' ? { ...open, before: open.before + c.text } : { ...open, after: open.after + c.text }
      continue
    }
    const isLast = i === all.length - 1
    if (open !== undefined && !isLast && c.text.length <= around) {
      open = { before: open.before + c.text, after: open.after + c.text }
      continue
    }
    if (open !== undefined) {
      out.push({ before: open.before + startOf(c.text), after: open.after + startOf(c.text) })
      open = undefined
    }
    lead = endOf(c.text)
  }
  return open === undefined ? out : [...out, open]
}
