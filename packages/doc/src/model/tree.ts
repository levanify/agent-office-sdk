import { child, element, elementsOf, withAttributes, withChildren, type Element, type Node } from '@office/ooxml'
import { childOrder } from './child-order.data.ts'
import { readBlockId, type BlockId } from './ids.ts'

export const idAttribute = 'k'
export const idOf = (e: Element): BlockId | undefined => readBlockId(e.attributes[idAttribute])
export const withId = (e: Element, id: BlockId): Element => withAttributes(e, { [idAttribute]: id })
export function withoutIds(e: Element): Element {
  const children = e.children.map((c) => (typeof c === 'string' ? c : withoutIds(c))),
    same = children.every((c, i) => c === e.children[i])
  return idOf(e) !== undefined
    ? { name: e.name, attributes: withAttributes(e, { [idAttribute]: undefined }).attributes, children }
    : same
      ? e
      : { ...e, children }
}

export const valueOf = (parent: Element | undefined, name: string): string | undefined =>
  child(parent, name)?.attributes['w:val']
export function switchOf(parent: Element | undefined, name: string): boolean | undefined {
  const e = child(parent, name)
  return e === undefined ? undefined : isOn(e.attributes['w:val'])
}
export const isOn = (text: string | undefined): boolean =>
  text === undefined || !(text === '0' || text === 'false' || text === 'off' || text === 'none')

const perUnit: ReadonlyMap<string, number> = new Map([
  ['pt', 1],
  ['pc', 12],
  ['pi', 12],
  ['in', 72],
  ['cm', 72 / 2.54],
  ['mm', 72 / 25.4],
])
export function lengthOf(text: string | undefined, parts = 20): number | undefined {
  if (text === undefined) return undefined
  const found = /^([+-]?[\d.]+)\s*([a-z]*)$/i.exec(text.trim()),
    value = Number(found?.[1])
  if (found === null || !Number.isFinite(value)) return undefined
  const unit = perUnit.get((found[2] ?? '').toLowerCase())
  return unit === undefined ? value / parts : value * unit
}
export const points = (parent: Element | undefined, name: string): number | undefined =>
  lengthOf(parent?.attributes[name])
export const twips = (value: number): number => Math.round(value * 20)
export const emuPerPoint = 12_700
export const wholeOf = (text: string | undefined, radix = 10): number | undefined => {
  const value = text === undefined ? Number.NaN : Number.parseInt(text, radix)
  return Number.isFinite(value) ? value : undefined
}

export function put(parent: Element, next: Element): Element {
  const order = childOrder.get(parent.name),
    rank = order?.indexOf(next.name) ?? -1
  if (order === undefined || rank < 0) throw new Error(`${next.name} has no place in ${parent.name}`)
  const here = parent.children.findIndex((c) => typeof c !== 'string' && c.name === next.name)
  if (here >= 0)
    return withChildren(
      parent,
      parent.children.map((c, i) => (i === here ? next : c)),
    )
  return withChildren(
    parent,
    beside(
      parent.children,
      (c) => {
        const at = order.indexOf(c.name)
        return at < 0 || at > rank
      },
      next,
    ),
  )
}
export function add(parent: Element, next: Element): Element {
  const order = childOrder.get(parent.name),
    rank = order?.indexOf(next.name) ?? -1
  if (order === undefined || rank < 0) throw new Error(`${next.name} has no place in ${parent.name}`)
  return withChildren(
    parent,
    beside(parent.children, (c) => order.indexOf(c.name) > rank, next),
  )
}
function beside(children: readonly Node[], after: (e: Element) => boolean, next: Element): readonly Node[] {
  const at = children.findIndex((c) => typeof c !== 'string' && after(c))
  return at < 0 ? [...children, next] : [...children.slice(0, at), next, ...children.slice(at)]
}
export const drop = (parent: Element, ...names: readonly string[]): Element =>
  parent.children.some((c) => typeof c !== 'string' && names.includes(c.name))
    ? withChildren(
        parent,
        parent.children.filter((c) => typeof c === 'string' || !names.includes(c.name)),
      )
    : parent

export function withProperties(owner: Element, name: string, change: (properties: Element) => Element): Element {
  const now = child(owner, name),
    next = change(now ?? element(name))
  if (next === now) return owner
  if (next.children.length === 0 && Object.keys(next.attributes).length === 0)
    return now === undefined
      ? owner
      : withChildren(
          owner,
          owner.children.filter((c) => c !== now),
        )
  if (now !== undefined)
    return withChildren(
      owner,
      owner.children.map((c) => (c === now ? next : c)),
    )
  const first = owner.children.findIndex((c) => typeof c !== 'string' && c.name !== 'w:tblPrEx')
  return withChildren(
    owner,
    first < 0 ? [...owner.children, next] : [...owner.children.slice(0, first), next, ...owner.children.slice(first)],
  )
}
export const setting = (name: string, value: string | number | boolean): Element =>
  value === true ? element(name) : element(name, { 'w:val': value === false ? '0' : value })
export const setOrDrop = (
  parent: Element,
  name: string,
  value: string | number | boolean | null | undefined,
): Element => (value === undefined ? parent : value === null ? drop(parent, name) : put(parent, setting(name, value)))

export function sameTree(a: Node | undefined, b: Node | undefined): boolean {
  if (a === b) return true
  if (a === undefined || b === undefined || typeof a === 'string' || typeof b === 'string') return false
  const left = Object.entries(a.attributes)
  return (
    a.name === b.name &&
    left.length === Object.keys(b.attributes).length &&
    left.every(([key, value]) => b.attributes[key] === value) &&
    a.children.length === b.children.length &&
    a.children.every((c, i) => sameTree(c, b.children[i]))
  )
}
export const chartIn = (e: Element | undefined): Element | undefined =>
  firstElement(e, 'c:chart') ?? firstElement(e, 'cx:chart')
export const firstElement = (e: Element | undefined, name: string): Element | undefined => {
  if (e === undefined) return undefined
  for (const c of elementsOf(e)) {
    const found = c.name === name ? c : firstElement(c, name)
    if (found !== undefined) return found
  }
  return undefined
}
