import { elementsOf, everyElement, mapElements, type Element } from '@office/ooxml'

export const namespaces = {
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main', r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
  c: 'http://schemas.openxmlformats.org/drawingml/2006/chart', mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
} as const

const ownPrefix = 'office:'
export const ownId = 'office:id'
export const withoutOwn = (tree: Element): Element => mapElements(tree, (e) => {
  const own = Object.keys(e.attributes).some((name) => name.startsWith(ownPrefix))
  return own ? { ...e, attributes: Object.fromEntries(Object.entries(e.attributes).filter(([name]) => !name.startsWith(ownPrefix))) } : e
})

const declared = (e: Element): ReadonlyMap<string, string> => new Map(Object.entries(e.attributes).flatMap(([name, value]) => (name.startsWith('xmlns:') ? [[name.slice(6), value]] : [])))
export function withItsNames(shape: Element, root: Element): Element {
  const known = declared(root), own = declared(shape), missing = new Map<string, string>()
  for (const e of everyElement(shape)) {
    for (const name of [e.name, ...Object.keys(e.attributes)]) {
      const prefix = name.includes(':') ? name.slice(0, name.indexOf(':')) : '', where = known.get(prefix)
      if (where !== undefined && !own.has(prefix) && !['p', 'a', 'r', 'xmlns', 'office'].includes(prefix)) missing.set(prefix, where)
    }
    const needs = e.name === 'mc:Choice' ? (e.attributes['Requires'] ?? '').split(' ') : []
    for (const prefix of needs) { const where = known.get(prefix); if (where !== undefined && !own.has(prefix)) missing.set(prefix, where) }
  }
  return missing.size === 0 ? shape : { ...shape, attributes: { ...Object.fromEntries([...missing].map(([prefix, where]) => [`xmlns:${prefix}`, where])), ...shape.attributes } }
}
const prefixOf = (name: string): string => (name.includes(':') ? name.slice(0, name.indexOf(':')) : '')
export function withDeclaredNames(tree: Element): Element {
  const missing = new Set<string>(), always = new Map<string, string>(Object.entries(namespaces))
  const look = (e: Element, known: ReadonlySet<string>): void => {
    const own = [...declared(e).keys()], here = own.length === 0 ? known : new Set([...known, ...own])
    for (const name of [e.name, ...Object.keys(e.attributes)]) { const prefix = prefixOf(name); if (!here.has(prefix) && always.has(prefix)) missing.add(prefix) }
    for (const c of elementsOf(e)) look(c, here)
  }
  look(tree, new Set())
  return missing.size === 0 ? tree : { ...tree, attributes: { ...tree.attributes, ...Object.fromEntries([...missing].map((prefix) => [`xmlns:${prefix}`, always.get(prefix) ?? ''])) } }
}
