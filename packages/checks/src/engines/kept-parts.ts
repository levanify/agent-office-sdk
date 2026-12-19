import { OfficePackage, resolvePath } from '@office/ooxml'
import { plainXml, type PlainElement, type PlainNode } from './plain-xml.ts'

export type What = 'part gone' | 'part added' | 'bytes' | 'gone' | 'added' | 'moved' | 'text' | `attribute ${string}`
export interface Changed { readonly part: string; readonly element: string; readonly what: What }
export interface May { readonly part: RegExp; readonly element: RegExp; readonly what?: RegExp; readonly inOne?: string }

const local = (name: string): string => name.slice(name.lastIndexOf('|') + 1)
const identity = ['r', 'Id', 'id', 'PartName', 'Extension', 'uri', 'name', 'paraId', 'pid', 'ref', 'min', 'sqref', 'styleId', 'abstractNumId', 'numId', 'numFmtId', 'type', 'idx'] as const
const kind = (e: PlainElement): string => (local(e.name) === 'c' && e.children.some((c) => typeof c !== 'string' && local(c.name) === 'f') ? 'c-with-formula' : local(e.name))
const named = (e: PlainElement): string => { for (const [n, v] of e.attributes) if (identity.some((i) => i === local(n)) && !/^r(?:|.*\|)id$/i.test(n)) return `${kind(e)}[${local(n)}=${v.replaceAll(/[[\]]/g, '')}]`; return kind(e) }
const isSpace = (n: PlainNode): boolean => typeof n === 'string' && n.trim() === ''
const content = (e: PlainElement): readonly PlainNode[] => (e.children.some((c) => typeof c !== 'string') && e.children.every((c) => typeof c !== 'string' || isSpace(c)) ? e.children.filter((c) => !isSpace(c)) : e.children)

function paired(before: readonly PlainElement[], after: readonly PlainElement[]): { readonly pairs: readonly (readonly [PlainElement, PlainElement, number])[]; readonly gone: readonly PlainElement[]; readonly added: readonly PlainElement[] } {
  const pairs: (readonly [PlainElement, PlainElement, number])[] = [], place = new Map(after.map((e, i) => [e, i])), left = new Set(after)
  let gone: readonly PlainElement[] = before
  for (const key of [(e: PlainElement) => e.print, named, (e: PlainElement) => e.name]) {
    const waiting = new Map<string, PlainElement[]>()
    for (const e of left) { const its = waiting.get(key(e)); if (its === undefined) waiting.set(key(e), [e]); else its.push(e) }
    for (const its of waiting.values()) its.reverse()
    gone = gone.filter((e) => {
      const next = waiting.get(key(e))?.pop()
      if (next === undefined) return true
      left.delete(next)
      pairs.push([e, next, place.get(next) ?? 0])
      return false
    })
  }
  return { pairs, gone, added: [...left] }
}
const unsaid: ReadonlyMap<string, string> = new Map([['sheet state', 'visible'], ['workbookView firstSheet', '0'], ['workbookView activeTab', '0']])
function elementChanges(before: PlainElement, after: PlainElement, at: string, tell: (element: string, what: What) => void): void {
  if (before.print === after.print) return
  for (const name of new Set([...before.attributes.keys(), ...after.attributes.keys()])) if ((before.attributes.get(name) ?? unsaid.get(`${local(before.name)} ${name}`)) !== (after.attributes.get(name) ?? unsaid.get(`${local(before.name)} ${name}`))) tell(at, `attribute ${local(name)}`)
  const [was, now] = [content(before), content(after)], text = (all: readonly PlainNode[]): string => all.filter((n) => typeof n === 'string').join('')
  if (text(was) !== text(now)) tell(at, 'text')
  const elements = (all: readonly PlainNode[]): readonly PlainElement[] => all.filter((n) => typeof n !== 'string')
  let [from, a, b] = [0, elements(was), elements(now)]
  while (from < a.length && from < b.length && a[from]?.print === b[from]?.print) from++
  a = a.slice(from); b = b.slice(from)
  while (a.length > 0 && a.at(-1)?.print === b.at(-1)?.print && b.length > 0) { a = a.slice(0, -1); b = b.slice(0, -1) }
  const { pairs, gone, added } = paired(a, b)
  const counted = (all: readonly PlainElement[], first: number): ReadonlyMap<PlainElement, string> => { const seen = new Map<string, number>(); return new Map(all.map((e) => { const name = named(e), n = (seen.get(name) ?? 0) + 1; seen.set(name, n); return [e, `${at}/${name}#${first}.${n}`] })) }
  const [had, have] = [counted(a, from), counted(b, from)]
  for (const e of gone) tell(had.get(e) ?? at, 'gone')
  for (const e of added) tell(have.get(e) ?? at, 'added')
  const order = new Map(a.map((e, i) => [e, i]))
  let last = -1
  for (const [was_, now_, place] of pairs.toSorted(([x], [y]) => (order.get(x) ?? 0) - (order.get(y) ?? 0))) {
    if (place < last) tell(have.get(now_) ?? at, 'moved'); else last = place
    elementChanges(was_, now_, have.get(now_) ?? at, tell)
  }
}
const relationsFile = (part: string): string => part.replace(/([^/]*)$/, '_rels/$1.rels')
function relationsIn(pack: OfficePackage, file: string): ReadonlyMap<string, string> {
  const from = file.replace(/_rels\/([^/]*)\.rels$/, '$1')
  return new Map((plainXml(pack.bytes(file) ?? new Uint8Array())?.children ?? []).flatMap((c) => {
    if (typeof c === 'string') return []
    const get = (name: string): string => c.attributes.get(name) ?? '', target = get('Target')
    return [[get('Id'), `${get('Type').replace(/^.*\//, '').replace('extendedProperties', 'extended-properties').replace('customProperties', 'custom-properties')} ${get('TargetMode') === 'External' ? `outside ${target}` : target.startsWith('#') ? target : resolvePath(from, target)}`] as const]
  }))
}
function relationChanges(part: string, was: ReadonlySet<string>, now: ReadonlySet<string>): readonly Changed[] {
  const only = (some: ReadonlySet<string>, others: ReadonlySet<string>, what: What): readonly Changed[] => [...some].filter((r) => !others.has(r)).map((r) => ({ part, element: `Relationships/${r.replace(/ .*$/, '')}`, what }))
  return [...only(was, now, 'gone'), ...only(now, was, 'added')]
}
const isXml = (path: string): boolean => /\.(?:xml|rels|vml|xsd|sigs)$/i.test(path)
const same = (a: Uint8Array, b: Uint8Array): boolean => Buffer.compare(a, b) === 0
function typesMeant(pack: OfficePackage): ReadonlyMap<string, string> {
  const root = plainXml(pack.bytes('[Content_Types].xml') ?? new Uint8Array()), defaults = new Map<string, string>(), own = new Map<string, string>()
  for (const e of root?.children ?? []) if (typeof e !== 'string') (local(e.name) === 'Default' ? defaults : own).set((e.attributes.get('Extension') ?? e.attributes.get('PartName')?.slice(1) ?? '').toLowerCase(), e.attributes.get('ContentType') ?? '')
  return new Map(pack.paths.map((p) => [p, own.get(p.toLowerCase()) ?? defaults.get(p.slice(p.lastIndexOf('.') + 1).toLowerCase()) ?? 'no type']))
}
export function changesOf(before: Uint8Array, after: Uint8Array): readonly Changed[] {
  const [was, now] = [OfficePackage.open(before), OfficePackage.open(after)], found: Changed[] = [], types = [typesMeant(was), typesMeant(now)] as const, here = new Set(now.paths)
  for (const part of now.paths) if (!was.paths.includes(part)) found.push({ part, element: '', what: 'part added' })
  for (const part of was.paths) {
    if (part === '[Content_Types].xml') continue
    if (!here.has(part)) { found.push({ part, element: '', what: 'part gone' }); continue }
    const [a, b] = [was.bytes(part) ?? new Uint8Array(), now.bytes(part) ?? new Uint8Array()]
    if (types[0].get(part) !== types[1].get(part)) found.push({ part, element: 'its type', what: 'attribute ContentType' })
    if (same(a, b) && !here.has(relationsFile(part))) continue
    const links = [relationsIn(was, relationsFile(part)), relationsIn(now, relationsFile(part))] as const
    const [x, y] = isXml(part) ? [plainXml(a, links[0]), plainXml(b, links[1])] : []
    if (same(a, b) && (x === undefined || y === undefined)) continue
    if (x === undefined || y === undefined) { found.push({ part, element: '', what: 'bytes' }); continue }
    if (part.endsWith('.rels')) { found.push(...relationChanges(part, new Set(relationsIn(was, part).values()), new Set(relationsIn(now, part).values()))); continue }
    if (x.name !== y.name) { found.push({ part, element: local(x.name), what: 'gone' }); continue }
    elementChanges(x, y, local(x.name), (element, what) => { found.push({ part, element, what }) })
  }
  return found
}
export const bare = (element: string): string => element.replace(/\[[^\]]*\]/g, '').replace(/#[\d.]+/g, '')
const inside = (c: Changed, name: string): string => { const steps = c.element.split('/'), at = steps.findLastIndex((step) => bare(step) === name); return at < 0 ? `${c.part} none ${c.element}` : `${c.part} ${steps.slice(0, at + 1).join('/')}` }
export function notAllowed(changes: readonly Changed[], may: readonly May[]): readonly Changed[] {
  const ones = new Map<May, string>()
  return changes.filter((c) => !may.some((m) => {
    if (!m.part.test(c.part) || !m.element.test(bare(c.element)) || !(m.what?.test(c.what) ?? true)) return false
    if (m.inOne === undefined) return true
    const at = inside(c, m.inOne), first = ones.get(m) ?? at
    ones.set(m, first)
    return first === at
  }))
}
export function inWords(changes: readonly Changed[], names: boolean): readonly string[] {
  const all = new Map<string, number>()
  for (const { part, element, what } of changes) { const says = `${names ? part : part.replace(/[^/]*$/, (f) => f.replace(/^.*?(\.\w+)?$/, '*$1'))} ${names ? element : bare(element)} ${what}`; all.set(says, (all.get(says) ?? 0) + 1) }
  return [...all].map(([says, n]) => (n === 1 ? says : `${n} x ${says}`))
}
