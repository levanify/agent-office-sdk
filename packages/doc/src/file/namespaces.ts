import { everyElement, namespaceOf, withAttributes, type Element } from '@office/ooxml'

const optional: readonly string[] = ['w14', 'w15', 'w16cid', 'w16se', 'wp14']
export function withNamespaces(root: Element): Element {
  const used = new Set<string>()
  for (const e of everyElement(root)) {
    const at = e.name.indexOf(':')
    if (at > 0) used.add(e.name.slice(0, at))
    for (const key of Object.keys(e.attributes)) { const mark = key.indexOf(':'); if (mark > 0 && !key.startsWith('xmlns') && !key.startsWith('xml:')) used.add(key.slice(0, mark)) }
  }
  const missing = [...used].filter((p) => root.attributes[`xmlns:${p}`] === undefined && namespaceOf(p) !== undefined && !declaredInside(root, p))
  if (missing.length === 0) return root
  const ignorable = (root.attributes['mc:Ignorable'] ?? '').split(/\s+/).filter((p) => p !== ''), extra = missing.filter((p) => optional.includes(p) && !ignorable.includes(p))
  const declarations = Object.fromEntries([...missing, ...(extra.length > 0 && root.attributes['xmlns:mc'] === undefined ? ['mc'] : [])].map((p) => [`xmlns:${p}`, namespaceOf(p)]))
  return withAttributes(root, { ...declarations, ...(extra.length === 0 ? {} : { 'mc:Ignorable': [...ignorable, ...extra].join(' ') }) })
}
const declaredInside = (root: Element, prefix: string): boolean => {
  const key = `xmlns:${prefix}`, undeclared = (e: Element): boolean => {
    if (key in e.attributes) return false
    return e.name.startsWith(`${prefix}:`) || Object.keys(e.attributes).some((k) => k.startsWith(`${prefix}:`)) || e.children.some((c) => typeof c !== 'string' && undeclared(c))
  }
  return !undeclared(root)
}
