import { likeness, pairLines } from '@office/core'

export interface Listed { readonly id: string | undefined; readonly name?: string | undefined; readonly kind: string; readonly print: string; readonly words: readonly string[]; readonly text: string }
export interface Matched { readonly oldOf: readonly (number | undefined)[]; readonly nowOf: readonly (number | undefined)[]; readonly unsure: ReadonlySet<number>; readonly twins: readonly (readonly number[])[] }
const good = 0.5, poor = 0.3, hopeless = 0.2

const placesOf = (list: readonly Listed[]): ReadonlyMap<string, number> => {
  const found = new Map<string, number>(), often = new Set<string>()
  for (const [i, { id }] of list.entries()) if (id !== undefined) { if (found.has(id)) often.add(id); found.set(id, i) }
  for (const id of often) found.delete(id)
  return found
}
const like = (a: Listed, b: Listed): number => (a.print === b.print ? 1 : likeness(a.words, b.words))
const couldBe = (a: Listed, b: Listed): boolean => a.kind === b.kind || a.kind === 'any' || b.kind === 'any'

function trustedIds(old: readonly Listed[], now: readonly Listed[], keepsIds: boolean): ReadonlySet<string> {
  const before = placesOf(old), after = placesOf(now), both: { readonly id: string; readonly a: Listed; readonly b: Listed; readonly like: number }[] = []
  if (!keepsIds) return new Set()
  for (const [id, i] of before) { const a = old[i], b = now[after.get(id) ?? -1]; if (a !== undefined && b !== undefined) both.push({ id, a, b, like: couldBe(a, b) ? like(a, b) : 0 }) }
  const fitting = both.filter((p) => p.like >= good).length
  if (fitting * 2 < both.length || fitting * 2 < Math.min(old.length, now.length)) return new Set()
  const newPrints = new Set(now.filter((b) => b.id === undefined || !before.has(b.id)).map((b) => b.print))
  return new Set(both.filter((p) => couldBe(p.a, p.b) && (p.like >= poor || !newPrints.has(p.a.print))).map((p) => p.id))
}
const between = (oldOf: readonly (number | undefined)[], i: number, j: number, sizes: readonly [number, number]): boolean => (j === 0 ? i === 0 : oldOf[j - 1] === i - 1) && (j === sizes[1] - 1 ? i === sizes[0] - 1 : oldOf[j + 1] === i + 1)
const namedOnce = (list: readonly Listed[]): ReadonlyMap<string, Listed> => {
  const found = new Map<string, Listed>(), often = new Set<string>()
  for (const l of list) { const { name } = l; if (name !== undefined) { if (found.has(name)) often.add(name); found.set(name, l) } }
  for (const name of often) found.delete(name)
  return found
}
function trustedNames(old: readonly Listed[], now: readonly Listed[]): ReadonlySet<string> {
  const after = namedOnce(now), shared = [...namedOnce(old)].flatMap(([name, a]) => { const b = after.get(name); return b === undefined ? [] : [{ name, isAlike: couldBe(a, b) && (a.text === b.text || like(a, b) >= poor) }] }), alikes = shared.filter((s) => s.isAlike)
  return new Set(alikes.length * 2 < shared.length ? [] : alikes.map((s) => s.name))
}
export function matchLists(old: readonly Listed[], now: readonly Listed[], keepsIds: boolean): Matched {
  const ids = trustedIds(old, now, keepsIds), named = ids.size > 0 ? new Set<string>() : trustedNames(old, now), line = (l: Listed) => ({ id: l.id !== undefined && ids.has(l.id) ? l.id : l.name !== undefined && named.has(l.name) ? `name ${l.name}` : undefined, print: `${l.kind} ${l.print}`, words: l.words })
  const pairs = pairLines(old.map(line), now.map(line)), nowOf: (number | undefined)[] = old.map(() => undefined), unsure = new Set(pairs.unsure)
  const oldOf = pairs.oldOf.map((i, j) => {
    const a = i === undefined ? undefined : old[i], b = now[j]
    if (i === undefined || a === undefined || b === undefined) return undefined
    const byId = a.id !== undefined && a.id === b.id && ids.has(a.id) || a.name !== undefined && a.name === b.name && named.has(a.name), closeness = like(a, b), holds = byId || a.kind === 'slide' && ids.size === 0 && between(pairs.oldOf, i, j, [old.length, now.length]) || couldBe(a, b) && (closeness === 1 || closeness >= hopeless && (ids.size === 0 || a.text !== '' && a.text === b.text))
    if (holds && closeness < hopeless) unsure.add(j)
    if (!holds) { unsure.delete(j); return undefined }
    nowOf[i] = j
    return i
  })
  return { oldOf, nowOf, unsure, twins: ids.size > 0 ? [] : pairs.twins.map((t) => t.old) }
}
