import type { Fault, Level } from './advice.ts'
import { isSame, labelOf, mapOf, NotUnderstood, own, readShape, walk, type Forms, type Shape } from './shape.ts'
import { accepts, mustAccept } from './what-fits.ts'

export interface Difference { readonly level: Level; readonly place: string; readonly fault: Fault; readonly why: string }
type Found = (place: string, fault: Fault, why: string, level?: Level) => void

const placesOf = (s: Shape): ReadonlyMap<string, Shape> => { const found = new Map<string, Shape>(); walk(s, '', (part, at) => { found.set(at, part) }); return found }
const hasTwins = (s: Shape): boolean => new Set((s.anyOf ?? []).map(labelOf)).size < (s.anyOf ?? []).length
export const hasTwinsAt = (s: Shape): readonly string[] => [...placesOf(s)].flatMap(([place, part]) => (hasTwins(part) ? [place] : []))
export function unreadable(written: unknown): string | undefined {
  try { readShape(written); return undefined } catch (problem) {
    if (problem instanceof NotUnderstood) return `${problem.place} ${problem.message}`
    throw problem
  }
}
type Meet = (was: Shape, is: Shape | undefined, at: string) => void
function pairs(was: Shape, is: Shape | undefined, at: string, fits: (was: Shape, is: Shape) => boolean, meet: Meet): void {
  meet(was, is, at)
  if (is === undefined) return
  const next = (a: Shape, b: Shape | undefined, below: string): void => { pairs(a, b, `${at}${below}`, fits, meet) }, map = mapOf(was)
  for (const [name, part] of Object.entries(was.properties ?? {})) next(part, own(is.properties, name), `.${name}`)
  if (was.items !== undefined) next(was.items, is.items, '[]')
  for (const [i, part] of (was.prefixItems ?? []).entries()) next(part, is.prefixItems?.[i], `[${i}]`)
  if (map !== undefined) next(map, mapOf(is), '.*')
  for (const choice of was.anyOf ?? []) {
    const all = is.anyOf ?? [is], fitting = all.filter((c) => fits(choice, c))
    for (const other of fitting.length > 0 ? fitting : all.filter((c) => labelOf(c) === labelOf(choice))) next(choice, other, labelOf(choice))
  }
}
function alike(a: Shape, b: Shape): readonly [Shape, Shape] {
  if ((a.anyOf === undefined) !== (b.anyOf === undefined)) return [a.anyOf === undefined ? { anyOf: [a] } : a, b.anyOf === undefined ? { anyOf: [b] } : b]
  if (a.items !== undefined && b.items !== undefined) { const [x, y] = alike(a.items, b.items); return rest({ ...a, items: x }, { ...b, items: y }) }
  return rest(a, b)
}
function rest(a: Shape, b: Shape): readonly [Shape, Shape] {
  if (a.properties === undefined || b.properties === undefined) return [a, b]
  const mine: Record<string, Shape> = { ...a.properties }, theirs: Record<string, Shape> = { ...b.properties }
  for (const [name, part] of Object.entries(a.properties)) { const other = own(b.properties, name); if (other !== undefined) [mine[name], theirs[name]] = alike(part, other) }
  return [{ ...a, properties: mine }, { ...b, properties: theirs }]
}
function judged(was: unknown, is: unknown, compare: (was: Shape, is: Shape, found: Found) => void): readonly Difference[] {
  const all: Difference[] = [], found: Found = (place, fault, why, level = 'breaks') => { all.push({ level, place, fault, why }) }
  if (isSame(was, is)) return []
  try { const [a, b] = alike(readShape(was), readShape(is)); compare(a, b, found) } catch (problem) {
    if (!(problem instanceof NotUnderstood)) throw problem
    found(problem.place, 'unclear', problem.message)
  }
  return all
}
function twins(before: ReadonlyMap<string, Shape>, after: ReadonlyMap<string, Shape>, found: Found): void {
  for (const [place, s] of [...before, ...after]) if (hasTwins(s) && !isSame(before.get(place), after.get(place))) found(place, 'unclear', 'has two forms that nothing tells apart')
}

export const cannotRead = (written: unknown, reader: unknown): readonly Difference[] => judged(written, reader, (old, now, found) => { mustAccept(now, old, '', found) })
export const takesDifferently = (was: unknown, is: unknown): readonly Difference[] => judged(was, is, (old, now, found) => {
  const before = placesOf(old), after = placesOf(now)
  mustAccept(now, old, '', found)
  twins(before, after, found)
  pairs(old, now, '', (s, next) => accepts(next, s), (s, next, place) => {
    if (next === undefined) { found(place, 'gone', 'was removed'); return }
    if (!isSame(s.default, next.default)) found(place, 'default', `the default was ${JSON.stringify(s.default)} and is now ${JSON.stringify(next.default)}`)
    if (s.description !== next.description) found(place, 'wording', 'is described with other words', 'test with agents')
  })
})

const bare = (field: string): readonly string[] => field.replace('?', '').split(/[|/]/)
function lessWithWord(was: Forms, is: Forms | undefined, place: string, found: Found): void {
  if (is?.by !== was.by) { found(place, 'missing', `does not say any more what comes with each ${was.by}`); return }
  const named = new Set(Object.values(was.forms).flat().flatMap(bare))
  for (const [word, promised] of Object.entries(was.forms)) {
    const now = own(is.forms, word) ?? []
    for (const field of promised.filter((f) => f.includes('/'))) if (now.some((f) => !f.includes('/') && isSame(bare(f).toSorted(), bare(field).toSorted()))) found(place, 'meaning', `"${word}" came with only one of ${bare(field).join(' and ')}, and now can have both`)
    for (const field of promised) if (!now.some((f) => isSame(bare(f).toSorted(), bare(field).toSorted()) && (field.endsWith('?') || !f.endsWith('?')))) found(place, 'missing', `"${word}" came with ${bare(field).join(' or ')}, and now may come without it`)
    for (const field of new Set(now.flatMap(bare))) if (named.has(field) && !promised.flatMap(bare).includes(field)) found(place, 'meaning', `"${word}" never came with ${field}, and now can`)
  }
}
export const givesDifferently = (was: unknown, is: unknown): readonly Difference[] => judged(was, is, (old, now, found) => {
  const before = placesOf(old), after = placesOf(now)
  mustAccept(old, now, '', (place, fault, why) => { found(place, fault === 'needed' ? 'missing' : fault, why) })
  twins(before, after, found)
  pairs(old, now, '', accepts, (s, next, place) => {
    if (next === undefined) { found(place, 'gone', 'was removed'); return }
    const quiet = (s.known ?? []).filter((w) => next.known?.includes(w) !== true), stopped = (s.type ?? []).filter((t) => t !== 'null' && next.type?.includes(t) === false && !(t === 'number' && next.type.includes('integer')))
    if (quiet.length > 0) found(place, 'words', `"${quiet.join('", "')}" is not sent any more`)
    if (stopped.length > 0) found(place, 'kind', `${stopped.join(' and ')} is not sent any more`)
    if (s.forms !== undefined) lessWithWord(s.forms, next.forms, place, found)
  })
})
