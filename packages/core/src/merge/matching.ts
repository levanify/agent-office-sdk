export interface LineToMatch { readonly id?: string | undefined; readonly print: string; readonly words: readonly string[] }
export interface Twins { readonly old: readonly number[]; readonly now: readonly number[] }
export interface Pairing {
  readonly oldOf: readonly (number | undefined)[]
  readonly gone: readonly number[]
  readonly moved: readonly number[]
  readonly unsure: readonly number[]
  readonly twins: readonly Twins[]
}
const alike = 0.3, sameOne = 0.5, largestGap = 250_000, largestSearch = 4_000_000

export function likeness(a: readonly string[], b: readonly string[]): number {
  if (a.length === 0 && b.length === 0) return 1
  const left = new Set(a), right = new Set(b)
  let shared = 0
  for (const word of right) if (left.has(word)) shared++
  return 2 * shared / (left.size + right.size)
}
function onlyOnce(lines: readonly LineToMatch[], key: (line: LineToMatch) => string | undefined, isFree: (at: number) => boolean): ReadonlyMap<string, number> {
  const found = new Map<string, number>(), often = new Set<string>()
  for (const [i, line] of lines.entries()) {
    const its = isFree(i) ? key(line) : undefined
    if (its === undefined) continue
    if (found.has(its)) often.add(its); else found.set(its, i)
  }
  for (const its of often) found.delete(its)
  return found
}
export function longestRun(values: readonly number[]): ReadonlySet<number> {
  const ends: number[] = [], before: number[] = []
  for (const [i, value] of values.entries()) {
    let low = 0, high = ends.length
    while (low < high) { const middle = (low + high) >> 1; if ((values[ends[middle] ?? 0] ?? 0) < value) low = middle + 1; else high = middle }
    before.push(low === 0 ? -1 : ends[low - 1] ?? -1)
    ends[low] = i
  }
  const run = new Set<number>()
  for (let i = ends.at(-1) ?? -1; i >= 0; i = before[i] ?? -1) run.add(i)
  return run
}

class Pairs {
  readonly old: readonly LineToMatch[]
  readonly now: readonly LineToMatch[]
  readonly #oldOf: (number | undefined)[]
  readonly #nowOf: (number | undefined)[]
  readonly #unsure = new Set<number>()
  constructor(old: readonly LineToMatch[], now: readonly LineToMatch[]) {
    this.old = old
    this.now = now
    this.#oldOf = now.map(() => undefined)
    this.#nowOf = old.map(() => undefined)
  }
  get oldOf(): readonly (number | undefined)[] { return this.#oldOf }
  get nowOf(): readonly (number | undefined)[] { return this.#nowOf }
  get unsure(): ReadonlySet<number> { return this.#unsure }
  readonly put = (i: number, j: number, sure = true): void => { this.#nowOf[i] = j; this.#oldOf[j] = i; if (!sure) this.#unsure.add(j) }
  readonly areFree = (i: number, j: number): boolean => i >= 0 && j >= 0 && i < this.old.length && j < this.now.length && this.nowOf[i] === undefined && this.oldOf[j] === undefined
  readonly areSame = (i: number, j: number): boolean => this.areFree(i, j) && this.old[i]?.print === this.now[j]?.print
  readonly byKey = (key: (line: LineToMatch) => string | undefined): void => {
    const before = onlyOnce(this.old, key, (i) => this.nowOf[i] === undefined), after = onlyOnce(this.now, key, (j) => this.oldOf[j] === undefined)
    for (const [its, i] of before) { const j = after.get(its); if (j !== undefined) this.put(i, j) }
  }
  readonly ends = (): void => {
    for (let i = 0; this.areSame(i, i); i++) this.put(i, i)
    for (let i = this.old.length - 1, j = this.now.length - 1; this.areSame(i, j); i--, j--) this.put(i, j)
  }
  readonly neighbours = (): void => {
    for (let j = 1; j < this.now.length; j++) { const i = this.oldOf[j - 1]; if (i !== undefined && this.areSame(i + 1, j)) this.put(i + 1, j) }
    for (let j = this.now.length - 2; j >= 0; j--) { const i = this.oldOf[j + 1]; if (i !== undefined && this.areSame(i - 1, j)) this.put(i - 1, j) }
  }
  inOrder(): ReadonlySet<number> {
    const at = this.oldOf.flatMap((i, j) => (i === undefined ? [] : [{ i, j }])), run = longestRun(at.map((p) => p.i))
    return new Set(at.filter((_, n) => run.has(n)).map((p) => p.j))
  }
  gaps(): readonly { readonly old: readonly number[]; readonly now: readonly number[] }[] {
    const stays = this.inOrder(), found: { readonly old: readonly number[]; readonly now: readonly number[] }[] = []
    let i = 0, j = 0
    const gap = (toOld: number, toNow: number): void => {
      const old = this.#freeIn(this.nowOf, i, toOld), now = this.#freeIn(this.oldOf, j, toNow)
      if (old.length > 0 && now.length > 0) found.push({ old, now })
      i = toOld + 1
      j = toNow + 1
    }
    for (const [at, from] of this.oldOf.entries()) if (from !== undefined && stays.has(at)) gap(from, at)
    gap(this.old.length, this.now.length)
    return found
  }
  #freeIn(list: readonly (number | undefined)[], from: number, to: number): readonly number[] { const free: number[] = []; for (let n = from; n < to; n++) if (list[n] === undefined) free.push(n); return free }
  readonly between = (old: readonly number[], now: readonly number[]): void => {
    const pairs = old.length * now.length > largestGap ? [] : this.#bestInOrder(old, now)
    let i = 0, j = 0
    const rest = (toOld: number, toNow: number): void => {
      if (toOld - i === toNow - j) for (let n = 0; n < toOld - i; n++) { const a = old[i + n], b = now[j + n]; if (a !== undefined && b !== undefined) this.put(a, b, false) }
      i = toOld + 1
      j = toNow + 1
    }
    for (const { a, b, like } of pairs) {
      rest(a, b)
      const from = old[a], to = now[b]
      if (from !== undefined && to !== undefined) this.put(from, to, like >= sameOne)
    }
    rest(old.length, now.length)
  }
  #like(i: number | undefined, j: number | undefined): number { const a = i === undefined ? undefined : this.old[i], b = j === undefined ? undefined : this.now[j]; return a === undefined || b === undefined ? 0 : a.print === b.print ? 1 : likeness(a.words, b.words) }
  #bestInOrder(old: readonly number[], now: readonly number[]): readonly { readonly a: number; readonly b: number; readonly like: number }[] {
    const wide = now.length + 1, best = new Float64Array((old.length + 1) * wide), like = new Float64Array(old.length * now.length)
    for (let a = old.length - 1; a >= 0; a--) for (let b = now.length - 1; b >= 0; b--) {
      const its = this.#like(old[a], now[b]), both = its < alike ? -1 : its + (best[(a + 1) * wide + b + 1] ?? 0)
      like[a * now.length + b] = its
      best[a * wide + b] = Math.max(both, best[(a + 1) * wide + b] ?? 0, best[a * wide + b + 1] ?? 0)
    }
    const pairs: { readonly a: number; readonly b: number; readonly like: number }[] = []
    for (let a = 0, b = 0; a < old.length && b < now.length;) {
      const its = like[a * now.length + b] ?? 0, here = best[a * wide + b] ?? 0
      if (its >= alike && Math.abs(here - its - (best[(a + 1) * wide + b + 1] ?? 0)) < 1e-9) { pairs.push({ a, b, like: its }); a++; b++ }
      else if ((best[(a + 1) * wide + b] ?? 0) >= (best[a * wide + b + 1] ?? 0)) a++
      else b++
    }
    return pairs
  }
  readonly farAway = (): void => {
    const old = this.#freeIn(this.nowOf, 0, this.old.length), now = this.#freeIn(this.oldOf, 0, this.now.length)
    if (old.length * now.length > largestSearch) return
    const bestFor = (from: readonly number[], of: (n: number) => number): number | undefined => {
      const scores = from.map((n) => ({ n, like: of(n) })).sort((a, b) => b.like - a.like), [first, second] = scores
      return first === undefined || first.like < sameOne || second !== undefined && second.like === first.like ? undefined : first.n
    }
    for (const j of now) {
      if ((this.now[j]?.words.length ?? 0) === 0) continue
      const i = bestFor(old.filter((n) => this.nowOf[n] === undefined), (n) => this.#like(n, j))
      if (i !== undefined && bestFor(now.filter((n) => this.oldOf[n] === undefined), (n) => this.#like(i, n)) === j) this.put(i, j, this.#like(i, j) > sameOne)
    }
  }
}
function twinsIn(pairs: Pairs): readonly Twins[] {
  const group = (lines: readonly LineToMatch[]): ReadonlyMap<string, readonly number[]> => Map.groupBy(lines.flatMap((line, i) => (line.words.length === 0 ? [] : [i])), (i) => lines[i]?.print ?? '')
  const old = group(pairs.old), now = group(pairs.now)
  return [...old].flatMap(([print, these]) => { const those = now.get(print) ?? []; return these.length < 2 || those.length >= these.length ? [] : [{ old: these, now: those }] })
}
export function pairLines(old: readonly LineToMatch[], now: readonly LineToMatch[]): Pairing {
  const pairs = new Pairs(old, now)
  pairs.byKey((line) => line.id)
  pairs.ends()
  pairs.byKey((line) => (line.words.length === 0 ? undefined : line.print))
  pairs.neighbours()
  for (const gap of pairs.gaps()) pairs.between(gap.old, gap.now)
  pairs.farAway()
  const stays = pairs.inOrder()
  return {
    oldOf: pairs.oldOf, gone: pairs.nowOf.flatMap((j, i) => (j === undefined ? [i] : [])), moved: pairs.oldOf.flatMap((i, j) => (i === undefined || stays.has(j) ? [] : [j])),
    unsure: [...pairs.unsure].sort((a, b) => a - b), twins: twinsIn(pairs),
  }
}
