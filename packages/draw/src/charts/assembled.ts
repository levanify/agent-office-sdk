import { child, element, elementsOf, everyElement, wrongNumber, type Element } from '@office/ooxml'
import { besideDeleted, eitherOr, orders } from './element-order.data.ts'

const places: ReadonlyMap<string, ReadonlyMap<string, { readonly rank: number; readonly many: boolean }>> = new Map(Object.entries(orders).map(([owner, order]) => [owner, new Map(order.split(' ').map((name, rank) => [name.replace('*', ''), { rank, many: name.endsWith('*') }]))]))
const placesIn = (owner: string): ReadonlyMap<string, { readonly rank: number; readonly many: boolean }> => {
  const found = places.get(owner)
  if (found === undefined) throw new Error(`No order is known for ${owner}`)
  return found
}
export const orderOf = (owner: string): readonly string[] => [...placesIn(owner).keys()]
export const standsOnce = (owner: string, name: string): boolean => placesIn(owner).get(name)?.many !== true
export function faultIn(owner: string, pieces: readonly Element[]): string | undefined {
  const order = placesIn(owner), names = pieces.map((p) => p.name), seen = new Set<string>()
  for (const name of names) {
    if (!order.has(name)) return `${name} has no place in ${owner}`
    if (seen.has(name) && order.get(name)?.many !== true) return `${name} is there twice in ${owner}`
    seen.add(name)
  }
  for (const p of pieces) for (const e of everyElement(p)) { const wrong = wrongNumber(e); if (wrong !== undefined) return wrong }
  const beside = owner.startsWith('c:dLbl') && seen.has('c:delete') ? names.find((name) => !besideDeleted.has(name)) : undefined
  if (beside !== undefined) return `c:delete and ${beside} exclude each other in ${owner}`
  const both = eitherOr.find((group) => group.filter((name) => seen.has(name)).length > 1)
  return both === undefined ? undefined : `${both.filter((name) => seen.has(name)).join(' and ')} exclude each other in ${owner}`
}
export function assembled(owner: string, name: string, pieces: readonly (Element | undefined)[]): Element {
  const present = pieces.filter((p) => p !== undefined), fault = faultIn(owner, present)
  if (fault !== undefined) throw new Error(fault)
  return element(name, {}, ranked(owner, present))
}
export const ranked = (owner: string, pieces: readonly Element[]): readonly Element[] => { const order = placesIn(owner), rank = (e: Element): number => order.get(e.name)?.rank ?? -1; return [...pieces].sort((a, b) => rank(a) - rank(b)) }
export const only = (owner: string, pieces: readonly Element[]): readonly Element[] => { const order = orderOf(owner); return pieces.filter((p) => order.includes(p.name)) }

export const value = (name: string, val: string | number | boolean): Element => element(name, { val })
export const valueOf = (parent: Element | undefined, name: string): string | undefined => child(parent, name)?.attributes['val']
export const isOn = (parent: Element | undefined, name: string): boolean | undefined => {
  const found = child(parent, name)
  if (found === undefined) return undefined
  const text = found.attributes['val']
  return text === undefined || text === '1' || text === 'true'
}
export function numberIn(parent: Element | undefined, name: string): number | undefined {
  const text = valueOf(parent, name)
  if (text === undefined || text.trim() === '') return undefined
  const read = Number(text.replace(/%$/, ''))
  return Number.isFinite(read) ? read : undefined
}
export const others = (parent: Element, ...taken: readonly string[]): readonly Element[] => elementsOf(parent).filter((c) => !taken.includes(c.name))
export function put(owner: string, parent: Element, next: Element): Element {
  const group = eitherOr.find((names) => names.includes(next.name)) ?? [next.name]
  return { ...assembled(owner, parent.name, [...elementsOf(parent).filter((c) => !group.includes(c.name) && c.name !== next.name), next]), attributes: parent.attributes }
}
export const pulled = (parent: Element, ...names: readonly string[]): Element => ({ ...parent, children: elementsOf(parent).filter((c) => !names.includes(c.name)) })
