import { child, element, elementsOf, type Element } from '@office/ooxml'
import { besideDeleted, eitherOr, orders, repeated } from './element-order.data.ts'

export const orderOf = (owner: string): readonly string[] => {
  const order = orders[owner]
  if (order === undefined) throw new Error(`No order is known for ${owner}`)
  return order.split(' ')
}
export function faultIn(owner: string, pieces: readonly Element[]): string | undefined {
  const order = orderOf(owner), names = pieces.map((p) => p.name), seen = new Set<string>()
  for (const name of names) {
    if (!order.includes(name)) return `${name} has no place in ${owner}`
    if (seen.has(name) && !repeated.has(name)) return `${name} is there twice in ${owner}`
    seen.add(name)
  }
  const beside = owner.startsWith('c:dLbl') && seen.has('c:delete') ? names.find((name) => !besideDeleted.has(name)) : undefined
  if (beside !== undefined) return `c:delete and ${beside} exclude each other in ${owner}`
  const both = eitherOr.find((group) => group.filter((name) => seen.has(name)).length > 1)
  return both === undefined ? undefined : `${both.filter((name) => seen.has(name)).join(' and ')} exclude each other in ${owner}`
}
export function assembled(owner: string, name: string, pieces: readonly (Element | undefined)[]): Element {
  const present = pieces.filter((p) => p !== undefined), fault = faultIn(owner, present)
  if (fault !== undefined) throw new Error(fault)
  const order = orderOf(owner)
  return element(name, {}, present.map((piece, i) => ({ piece, rank: order.indexOf(piece.name) * 10_000 + i })).sort((a, b) => a.rank - b.rank).map((x) => x.piece))
}
export const ranked = (owner: string, pieces: readonly Element[]): readonly Element[] => { const order = orderOf(owner); return [...pieces].sort((a, b) => order.indexOf(a.name) - order.indexOf(b.name)) }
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
