export interface Word { readonly text: string; readonly x: number; readonly y: number; readonly right: number; readonly bottom: number }
export interface Grey { readonly width: number; readonly height: number; readonly dots: Uint8Array }
export interface SeenPage { readonly words: readonly Word[]; readonly picture: Grey }
export interface Moved { readonly x: number; readonly y: number; readonly across: number; readonly down: number }
export interface PageScore {
  readonly picture: number; readonly places: number; readonly breaks: number
  readonly missing: readonly string[]; readonly extra: readonly string[]; readonly swapped: readonly string[]; readonly broken: readonly string[]; readonly moved: readonly Moved[]
}

const plain = (text: string): string => text.normalize('NFKC').replaceAll(/[\u2010-\u2015\u2212]/g, '-').replaceAll(/[\u2018\u2019]/g, "'").replaceAll(/[\u201C\u201D]/g, '"')
const away = (a: Word, b: Word): number => Math.hypot(a.x - b.x, (a.y + a.bottom - b.y - b.bottom) / 2)
const sameLine = (a: Word, b: Word): boolean => b.x > a.x && Math.min(a.bottom, b.bottom) - Math.max(a.y, b.y) > 0.4 * Math.min(a.bottom - a.y, b.bottom - b.y)
interface Pair { readonly ours: Word; readonly theirs: Word }
function pairs(ours: readonly Word[], theirs: readonly Word[]): { readonly paired: readonly Pair[]; readonly missing: readonly Word[]; readonly extra: readonly Word[] } {
  const waiting = new Map<string, Word[]>(), paired: Pair[] = [], extra: Word[] = []
  for (const w of theirs) waiting.set(plain(w.text), [...waiting.get(plain(w.text)) ?? [], w])
  const near = ours.map((w) => ({ w, best: Math.min(...(waiting.get(plain(w.text)) ?? []).map((t) => away(w, t)), Infinity) })).toSorted((a, b) => a.best - b.best)
  for (const { w } of near) {
    const its = waiting.get(plain(w.text)) ?? [], best = its.reduce<Word | undefined>((least, t) => (least === undefined || away(w, t) < away(w, least) ? t : least), undefined)
    if (best === undefined) { extra.push(w); continue }
    its.splice(its.indexOf(best), 1)
    paired.push({ ours: w, theirs: best })
  }
  return { paired, extra, missing: [...waiting.values()].flat() }
}
const close = 4
function swappedIn(paired: readonly Pair[]): readonly string[] {
  const far = paired.filter((p) => away(p.ours, p.theirs) > close * 2)
  return far.flatMap((a, i) => far.slice(i + 1).filter((b) => plain(a.ours.text) !== plain(b.ours.text) && takesPlace(a.ours, b.theirs) && takesPlace(b.ours, a.theirs)).map((b) => `${a.ours.text} and ${b.ours.text}`))
}
const takesPlace = (a: Word, b: Word): boolean => Math.abs(a.y - b.y) < close * 2 && (Math.abs(a.x - b.x) < close * 2 || Math.abs(a.right - b.right) < close * 2 || Math.abs(a.x + a.right - b.x - b.right) < close * 4)
function breaksOf(ours: readonly Word[], paired: readonly Pair[]): { readonly asked: number; readonly broken: readonly string[] } {
  const theirs = new Map(paired.map((p) => [p.ours, p.theirs])), broken: string[] = []
  let asked = 0
  for (const [i, word] of ours.entries()) {
    const next = ours[i + 1], [a, b] = [theirs.get(word), next === undefined ? undefined : theirs.get(next)]
    if (next === undefined || a === undefined || b === undefined) continue
    const [here, there] = [sameLine(word, next), sameLine(a, b)]
    if (!here && !there) continue
    asked++
    if (here !== there) broken.push(`${word.text} | ${next.text}`)
  }
  return { asked, broken }
}
const at = ({ width, height, dots }: Grey, x: number, y: number): number => (x < 0 || y < 0 || x >= width || y >= height ? 255 : dots[y * width + x] ?? 255)
const block = 16
function alike(a: Grey, b: Grey): number {
  let total = 0, inked = 0
  for (let top = 0; top < Math.max(a.height, b.height); top += block) for (let left = 0; left < Math.max(a.width, b.width); left += block) {
    let [sa, sb, saa, sbb, sab] = [0, 0, 0, 0, 0]
    for (let y = top; y < top + block; y++) for (let x = left; x < left + block; x++) { const [p, q] = [at(a, x, y), at(b, x, y)]; sa += p; sb += q; saa += p * p; sbb += q * q; sab += p * q }
    const n = block * block, [ma, mb] = [sa / n, sb / n]
    if (ma > 254.5 && mb > 254.5) continue
    inked++
    total += ((2 * ma * mb + 6.5) * (2 * (sab / n - ma * mb) + 58.5)) / ((ma * ma + mb * mb + 6.5) * (saa / n - ma * ma + sbb / n - mb * mb + 58.5))
  }
  return inked === 0 ? 1 : total / inked
}
const tile = 48, farthest = 6
function movedIn(a: SeenPage, b: SeenPage): readonly Moved[] {
  const covered = (x: number, y: number): boolean => [a, b].some(({ words }) => words.some((w) => w.x - farthest < x + tile && w.right + farthest > x && w.y - farthest < y + tile && w.bottom + farthest > y)), found: Moved[] = []
  const differs = (left: number, top: number, across: number, down: number): number => { let sum = 0; for (let y = top; y < top + tile; y += 1) for (let x = left; x < left + tile; x += 1) sum += Math.abs(at(a.picture, x, y) - at(b.picture, x - across, y - down)); return sum }
  for (let top = 0; top < a.picture.height; top += tile) for (let left = 0; left < a.picture.width; left += tile) {
    if (covered(left, top)) continue
    const still = differs(left, top, 0, 0)
    if (still < tile * 40) continue
    let best = { across: 0, down: 0, sum: still }
    for (let down = -farthest; down <= farthest; down++) for (let across = -farthest; across <= farthest; across++) { const sum = differs(left, top, across, down); if (sum < best.sum * 0.98 || (sum <= best.sum && Math.hypot(across, down) < Math.hypot(best.across, best.down))) best = { across, down, sum } }
    if (best.sum < still * 0.35 && Math.hypot(best.across, best.down) >= 2) found.push({ x: left, y: top, across: best.across, down: best.down })
  }
  return found
}
export function scoreOf(ours: SeenPage, theirs: SeenPage): PageScore {
  const { paired, missing, extra } = pairs(ours.words, theirs.words), { asked, broken } = breaksOf(ours.words, paired), words = Math.max(1, ours.words.length, theirs.words.length)
  return {
    picture: alike(ours.picture, theirs.picture), places: ours.words.length + theirs.words.length === 0 ? 1 : paired.filter((p) => away(p.ours, p.theirs) <= close).length / words, breaks: asked === 0 ? 1 : 1 - broken.length / asked,
    missing: missing.map((w) => w.text), extra: extra.map((w) => w.text), swapped: swappedIn(paired), broken, moved: movedIn(ours, theirs),
  }
}
