import type { Element, Node } from './element.ts'
import { prefixes, strictNamespaces } from './prefixes.data.ts'
import { readXml } from './read.ts'
import { writeXml } from './write.ts'

const transitional = (uri: string): string => strictNamespaces.get(uri) ?? uri
export function namespaceOf(prefix: string): string | undefined {
  for (const [uri, own] of prefixes) if (own === prefix) return uri
  return undefined
}

function oddlyQuoted(text: string): boolean {
  for (const { index } of text.matchAll(/=\s*'|\s=\s*"|=\s+"/g)) {
    let at = index
    while (at > 0 && text.charCodeAt(at) !== 60 && text.charCodeAt(at) !== 62) at--
    if (text.charCodeAt(at) === 60 && text.charCodeAt(at + 1) !== 63) return true
  }
  return false
}
function usual(text: string): boolean {
  if (text.includes('<!') || oddlyQuoted(text)) return false
  for (let at = text.indexOf('xmlns'); at >= 0; at = text.indexOf('xmlns', at + 5)) {
    const is = text.indexOf('=', at), prefix = text.charAt(at + 5) === ':' ? text.slice(at + 6, is).trim() : ''
    let from = is + 1
    while (text.charCodeAt(from) <= 32) from++
    const uri = text.slice(from + 1, text.indexOf(text.charAt(from), from + 1)), known = prefixes.get(uri)
    if (strictNamespaces.has(uri) || (known === undefined ? prefix === '' || namespaceOf(prefix) !== undefined : known !== prefix)) return false
  }
  return true
}

type Scope = ReadonlyMap<string, string>
const declared = (e: Element): readonly (readonly [string, string])[] =>
  Object.entries(e.attributes).flatMap(([name, value]): readonly (readonly [string, string])[] => (name === 'xmlns' ? [['', transitional(value)]] : name.startsWith('xmlns:') ? [[name.slice(6), transitional(value)]] : []))

export function rename(root: Element): Element {
  const used = new Map<string, string>()
  const prefixFor = (uri: string, wanted: string): string => {
    const prefix = prefixes.get(uri) ?? (wanted === '' || namespaceOf(wanted) !== undefined ? `n${used.size}` : wanted)
    const before = [...used].find(([, has]) => has === uri)
    if (before !== undefined) return before[0]
    used.set(prefix, uri)
    return prefix
  }
  const named = (name: string, scope: Scope, element: boolean): string => {
    const mark = name.indexOf(':'), own = mark < 0 ? '' : name.slice(0, mark)
    if (own === 'xml' || (mark < 0 && !element)) return name
    const uri = scope.get(own)
    if (uri === undefined) return name
    const next = prefixFor(uri, own)
    return next === '' ? name.slice(mark + 1) : `${next}:${name.slice(mark + 1)}`
  }
  const listed = (text: string, scope: Scope): string => text.split(/\s+/).filter((p) => p !== '').map((p) => { const uri = scope.get(p); return uri === undefined ? p : prefixFor(uri, p) }).join(' ')
  const walk = (e: Element, outer: Scope): Element => {
    const own = declared(e), scope = own.length === 0 ? outer : new Map([...outer, ...own])
    const name = named(e.name, scope, true)
    const attributes = Object.entries(e.attributes).flatMap(([key, value]): readonly (readonly [string, string])[] => {
      if (key === 'xmlns' || key.startsWith('xmlns:') || key === 'conformance') return []
      const next = named(key, scope, false)
      return [[next, next === 'mc:Ignorable' || (name === 'mc:Choice' && key === 'Requires') ? listed(value, scope) : value]]
    })
    return { name, attributes: Object.fromEntries(attributes), children: e.children.map((c): Node => (typeof c === 'string' ? c : walk(c, scope))) }
  }
  const next = walk(root, new Map())
  const declarations = [...used].map(([prefix, uri]): readonly [string, string] => [prefix === '' ? 'xmlns' : `xmlns:${prefix}`, uri])
  return { ...next, attributes: { ...Object.fromEntries(declarations), ...next.attributes } }
}

export function canonicalXml(text: string): string {
  const plain = text.charCodeAt(0) === 0xfeff ? text.slice(1) : text
  return usual(plain) ? plain : writeXml(rename(readXml(plain)))
}
