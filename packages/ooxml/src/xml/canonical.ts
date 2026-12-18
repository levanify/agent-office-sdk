import { elementsOf, type Element, type Node } from './element.ts'
import { isDeclaration, nameOf, namesIn, outside, scopeIn, type NamedIn, type Scope } from './meaning.ts'
import { prefixes, strictNamespaces } from './prefixes.data.ts'
import { readXml } from './read.ts'
import { writeXml } from './write.ts'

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
  const uses = new Map<string, string>()
  for (let at = text.indexOf('xmlns'); at >= 0; at = text.indexOf('xmlns', at + 5)) {
    const is = text.indexOf('=', at), prefix = text.charAt(at + 5) === ':' ? text.slice(at + 6, is).trim() : ''
    let from = is + 1
    while (text.charCodeAt(from) <= 32) from++
    const uri = text.slice(from + 1, text.indexOf(text.charAt(from), from + 1)), known = prefixes.get(uri)
    if (strictNamespaces.has(uri) || (known === undefined ? prefix === '' || namespaceOf(prefix) !== undefined : known !== prefix) || (uses.get(prefix) ?? uri) !== uri) return false
    uses.set(prefix, uri)
  }
  return true
}

class Prefixes {
  readonly #used = new Map<string, string>()
  constructor(root: Element) { const plain = plainName(root, outside); if (plain !== undefined) this.#used.set('', plain) }
  for(uri: string, wanted: string, bare: boolean): string {
    for (const [prefix, has] of this.#used) if (has === uri && (bare || prefix !== '')) return prefix
    const known = prefixes.get(uri), first = known ?? (namespaceOf(wanted) === undefined ? wanted : '')
    let prefix = first
    for (let n = this.#used.size; prefix === '' || this.#used.has(prefix); n++) prefix = `n${n}`
    this.#used.set(prefix, uri)
    return prefix
  }
  get plain(): string { return this.#used.get('') ?? '' }
  get declarations(): Readonly<Record<string, string>> { return Object.fromEntries([...this.#used].map(([prefix, uri]) => [prefix === '' ? 'xmlns' : `xmlns:${prefix}`, uri])) }
}
function plainName(e: Element, outer: Scope): string | undefined {
  const scope = scopeIn(e, outer), uri = scope.get(nameOf(e.name).prefix)
  if (uri !== undefined && prefixes.get(uri) === '') return uri
  for (const c of elementsOf(e)) { const found = plainName(c, scope); if (found !== undefined) return found }
  return undefined
}

export function rename(root: Element): Element {
  const used = new Prefixes(root), joined = (prefix: string, local: string): string => (prefix === '' ? local : `${prefix}:${local}`)
  const prefixed = (said: string, scope: Scope): string => { const uri = scope.get(said); return uri === undefined || uri === '' ? said : used.for(uri, said, false) }
  const saying = (value: string, kind: NamedIn | undefined, scope: Scope): string => {
    if (kind === undefined) return value
    return value.split(/\s+/).filter((p) => p !== '').map((said) => { if (kind === 'prefixes') return prefixed(said, scope); const { prefix, local } = nameOf(said); return prefix === '' ? said : joined(prefixed(prefix, scope), local) }).join(' ')
  }
  const walk = (e: Element, outer: Scope, plain: string): Element => {
    const scope = scopeIn(e, outer), { prefix, local } = nameOf(e.name), uri = scope.get(prefix) ?? '', next = uri === '' ? '' : used.for(uri, prefix, true), here = next === '' ? uri : plain
    const attributes = Object.entries(e.attributes).flatMap(([key, value]): readonly (readonly [string, string])[] => {
      const own = nameOf(key), space = own.prefix === '' ? '' : scope.get(own.prefix) ?? ''
      return isDeclaration(key) || key === 'conformance' ? [] : [[space === '' ? key : joined(used.for(space, own.prefix, false), own.local), saying(value, namesIn(`${uri} ${local}`, space, own.local), scope)]]
    })
    return { name: uri === '' ? e.name : joined(next, local), attributes: { ...(here === plain ? {} : { xmlns: here }), ...Object.fromEntries(attributes) }, children: e.children.map((c): Node => (typeof c === 'string' ? c : walk(c, scope, here))) }
  }
  const next = walk(root, outside, used.plain)
  return { ...next, attributes: { ...used.declarations, ...next.attributes } }
}

export function canonicalXml(text: string): string {
  const plain = text.charCodeAt(0) === 0xfeff ? text.slice(1) : text
  return usual(plain) ? plain : writeXml(rename(readXml(plain)))
}
