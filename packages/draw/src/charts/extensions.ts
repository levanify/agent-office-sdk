import { child, childrenOf, element, elementsOf, namespaceOf, withChildren, type Element } from '@office/ooxml'
import { ourNamespace } from './chart-rules.data.ts'

export const extension = (list: Element | undefined, uri: string): Element | undefined =>
  childrenOf(list, 'c:ext').find((e) => e.attributes['uri']?.toLowerCase() === uri.toLowerCase())
export function withExtension(list: Element | undefined, uri: string, next: Element | undefined): Element | undefined {
  const kept = childrenOf(list, 'c:ext').filter((e) => e.attributes['uri']?.toLowerCase() !== uri.toLowerCase())
  const all = next === undefined || next.children.length === 0 ? kept : [...kept, next]
  return all.length === 0 ? undefined : element('c:extLst', {}, all)
}
export const putExtension = (
  pieces: readonly Element[],
  uri: string,
  next: Element | undefined,
): readonly Element[] => {
  const list = withExtension(
      pieces.find((p) => p.name === 'c:extLst'),
      uri,
      next,
    ),
    rest = pieces.filter((p) => p.name !== 'c:extLst')
  return list === undefined ? rest : [...rest, list]
}
export const extensionIn = (pieces: readonly Element[], uri: string): Element | undefined =>
  extension(
    pieces.find((p) => p.name === 'c:extLst'),
    uri,
  )

const always: readonly (readonly [string, string])[] = [
  ['c', 'http://schemas.openxmlformats.org/drawingml/2006/chart'],
  ['a', 'http://schemas.openxmlformats.org/drawingml/2006/main'],
  ['r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'],
]
const prefixOf = (name: string): string | undefined => {
  const mark = name.indexOf(':')
  return mark < 0 ? undefined : name.slice(0, mark)
}
export function prefixesUsed(tree: Element, skips: (e: Element) => boolean = () => false): ReadonlySet<string> {
  const used = new Set<string>()
  const add = (prefix: string | undefined): void => {
    if (prefix !== undefined && prefix !== 'xml' && prefix !== 'xmlns') used.add(prefix)
  }
  const look = (e: Element): void => {
    add(prefixOf(e.name))
    for (const name in e.attributes) add(prefixOf(name))
    if (e.name === 'mc:Choice')
      for (const prefix of (e.attributes['Requires'] ?? '').split(/\s+/)) if (prefix !== '') used.add(prefix)
    for (const c of e.children) if (typeof c !== 'string' && !skips(c)) look(c)
  }
  look(tree)
  return used
}
const isExtension = (e: Element): boolean => e.name === 'c:ext' || e.name === 'cx:ext'
export function declared(tree: Element, extra: readonly (readonly [string, string])[]): Element {
  const known = new Map<string, string>([...always, ['ao', ourNamespace], ...extra]),
    fixed = new Set(always.map(([prefix]) => prefix))
  const named = (used: ReadonlySet<string>): Element['attributes'] =>
    Object.fromEntries(
      [...used]
        .filter((prefix) => !fixed.has(prefix))
        .sort()
        .flatMap((prefix): readonly (readonly [string, string])[] => {
          const uri = known.get(prefix) ?? namespaceOf(prefix)
          return uri === undefined ? [] : [[`xmlns:${prefix}`, uri]]
        }),
    )
  const root = prefixOf(tree.name),
    within = (used: ReadonlySet<string>): Element['attributes'] =>
      named(new Set([...used].filter((prefix) => prefix !== root)))
  const inside = (e: Element): Element => {
    const children = e.children.map((c) =>
      typeof c === 'string'
        ? c
        : isExtension(c)
          ? { ...c, attributes: { ...c.attributes, ...within(prefixesUsed(c)) } }
          : inside(c),
    )
    return children.some((c, i) => c !== e.children[i]) ? { ...e, children } : e
  }
  return {
    ...inside(tree),
    attributes: {
      ...Object.fromEntries(always.map(([prefix, uri]) => [`xmlns:${prefix}`, uri])),
      ...named(prefixesUsed(tree, isExtension)),
      ...tree.attributes,
    },
  }
}
export function carryingNames(tree: Element): Element {
  const root = `xmlns:${prefixOf(tree.name) ?? ''}`,
    known = new Map(
      Object.entries(tree.attributes).flatMap(([n, uri]) =>
        n.startsWith('xmlns:') && n !== root && !always.some(([prefix]) => n === `xmlns:${prefix}`)
          ? [[n.slice(6), uri] as const]
          : [],
      ),
    )
  if (known.size === 0) return tree
  const foreign = (e: Element): boolean =>
    isExtension(e) ||
    e.name === 'mc:Choice' ||
    known.has(prefixOf(e.name) ?? '') ||
    Object.keys(e.attributes).some((n) => known.has(prefixOf(n) ?? ''))
  const inside = (e: Element): Element => {
    const children = e.children.map((c) =>
      typeof c === 'string'
        ? c
        : foreign(c)
          ? {
              ...c,
              attributes: {
                ...Object.fromEntries(
                  [...prefixesUsed(c)].sort().flatMap((prefix) => {
                    const uri = known.get(prefix)
                    return uri === undefined ? [] : [[`xmlns:${prefix}`, uri]]
                  }),
                ),
                ...c.attributes,
              },
            }
          : inside(c),
    )
    return children.some((c, i) => c !== e.children[i]) ? { ...e, children } : e
  }
  return inside(tree)
}
export interface Plain {
  readonly tree: Element
  readonly prefixes: readonly (readonly [string, string])[]
  readonly clash: boolean
}
export function undeclared(tree: Element): Plain {
  const found = new Map<string, string>()
  let clash = false
  const walk = (e: Element): Element => {
    let own = false
    for (const name in e.attributes) {
      if (name === 'xmlns') clash = true
      if (!name.startsWith('xmlns:')) continue
      own = true
      const prefix = name.slice(6),
        uri = e.attributes[name] ?? ''
      if ((found.get(prefix) ?? uri) !== uri) clash = true
      found.set(prefix, uri)
    }
    const bare =
      e.children.length === 1 && typeof e.children[0] === 'string'
        ? e.children
        : e.children
            .filter((c) => typeof c !== 'string' || c.trim() !== '' || elementsOf(e).length === 0)
            .map((c) => (typeof c === 'string' ? c : walk(c)))
    return {
      name: e.name,
      attributes: own
        ? Object.fromEntries(Object.entries(e.attributes).filter(([name]) => !name.startsWith('xmlns:')))
        : e.attributes,
      children: bare,
    }
  }
  const plain = walk(tree),
    used = prefixesUsed(plain)
  return {
    tree: plain,
    clash,
    prefixes: [...found]
      .filter(
        ([prefix]) =>
          used.has(prefix) &&
          prefix !== 'ao' &&
          !always.some(([p]) => p === prefix) &&
          namespaceOf(prefix) === undefined,
      )
      .sort(([a], [b]) => (a < b ? -1 : 1)),
  }
}
export const ourPiece = (list: Element | undefined, uri: string, name: string): Element | undefined =>
  child(extension(list, uri), name)
export const withPieces = (
  ext: Element | undefined,
  uri: string,
  pieces: readonly Element[],
  names: readonly string[],
): Element =>
  withChildren(ext ?? element('c:ext', { uri }), [
    ...pieces,
    ...(ext === undefined ? [] : elementsOf(ext).filter((e) => !names.includes(e.name))),
  ])
