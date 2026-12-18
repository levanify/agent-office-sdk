import { isElement, type Element, type Node } from '@office/ooxml'
import { isRewritten, isRewrittenExtension, rivals, sameMeaning, valueAt } from './same-meaning.ts'

interface Keyed { readonly key: string; readonly node: Node }
function keyed(e: Element): readonly Keyed[] {
  const times = new Map<string, number>()
  return e.children.map((node) => {
    const name = !isElement(node) ? 'text' : node.name.endsWith(':ext') && node.attributes['uri'] !== undefined ? node.attributes['uri'] : rivals(node.name)[0] ?? node.name, before = times.get(name) ?? 0
    times.set(name, before + 1)
    return { key: `${name} ${before}`, node }
  })
}
const mayBeDropped = (node: Node): boolean => isElement(node) && (node.name.endsWith(':extLst') || node.name.endsWith(':ext') && node.attributes['uri'] !== undefined)
const sameNode = (a: Node, b: Node): boolean => (isElement(a) && isElement(b) ? a.name === b.name && sameMeaning(a, b) : a === b)

export function over(mine: Element, gave: Element, came: Element): Element {
  if (gave === came || sameMeaning(gave, came)) return mine
  const attributes: Record<string, string> = { ...mine.attributes }
  for (const name of new Set([...Object.keys(gave.attributes), ...Object.keys(came.attributes)])) {
    if (isRewritten(name) || valueAt(gave, name) === valueAt(came, name)) continue
    const next = came.attributes[name]
    if (next === undefined) delete attributes[name]; else attributes[name] = next
  }
  return { name: came.name, attributes, children: childrenOver(mine, gave, came) }
}
function childrenOver(mine: Element, gave: Element, came: Element): readonly Node[] {
  const ours = keyed(mine), here = new Map(ours.map((k) => [k.key, k.node])), old = new Map(keyed(gave).map((k) => [k.key, k.node])), out: Keyed[] = [], placed = new Set<string>()
  for (const { key, node } of keyed(came)) {
    const was = old.get(key), own = here.get(key)
    if (isElement(node) && isRewrittenExtension(node) && own === undefined) continue
    if (was !== undefined && own === undefined && sameNode(was, node)) continue
    placed.add(key)
    const next = own === undefined || was === undefined ? node : !isElement(node) || !isElement(was) || !isElement(own) ? (node === was ? own : node) : was.name === node.name && own.name === was.name ? over(own, was, node) : sameNode(was, node) ? own : node
    out.push({ key, node: next })
  }
  let after = -1
  for (const { key, node } of ours) {
    const at = out.findIndex((k) => k.key === key)
    if (at >= 0) { after = at; continue }
    if (placed.has(key) || old.has(key) && !mayBeDropped(old.get(key) ?? '')) continue
    out.splice(after + 1, 0, { key, node })
    after++
  }
  return out.map((k) => k.node)
}
export function overMaybe(mine: Element | undefined, gave: Element | undefined, came: Element | undefined): Element | undefined {
  if (sameMeaning(gave, came)) return mine
  if (came === undefined) return undefined
  const none: Element = { name: came.name, attributes: {}, children: [] }
  return mine === undefined && gave === undefined ? came : over(mine ?? none, gave ?? none, came)
}
export const differs = (gave: Element | undefined, came: Element | undefined): boolean => !sameMeaning(gave, came) && !sameMeaning(gave, overMaybe(gave, gave, came))
