export interface PlainElement { readonly name: string; readonly attributes: ReadonlyMap<string, string>; readonly children: readonly PlainNode[]; readonly print: string }
export type PlainNode = PlainElement | string

const entities: ReadonlyMap<string, string> = new Map([['lt', '<'], ['gt', '>'], ['amp', '&'], ['quot', '"'], ['apos', "'"]])
const read = (text: string): string => (text.includes('&') ? text.replace(/&(#x[\da-f]+|#\d+|\w+);/gi, (all, name: string) => (name.startsWith('#') ? String.fromCodePoint(name[1] === 'x' ? Number.parseInt(name.slice(2), 16) : Number(name.slice(1))) : entities.get(name) ?? all)) : text)
const inValue = (text: string): string => read(text.replace(/\r\n|[\r\n\t]/g, ' '))
type Names = ReadonlyMap<string, string>
const strict = 'http://purl.oclc.org/ooxml/'
const inBothEditions = (space: string): string => (space === 'http://schemas.microsoft.com/office/word/2010/11/wordml' ? 'http://schemas.microsoft.com/office/word/2012/wordml' : space.startsWith(strict) ? `http://schemas.openxmlformats.org/${space.slice(strict.length).replace(/\/([^/]+)$/, (_, last: string) => `/2006/${last.replace(/[A-Z]/g, (c) => `-${c.toLowerCase()}`)}`).replace('spreadsheet-drawing', 'spreadsheetDrawing').replace('custom-xml', 'customXml').replace('wordprocessing-drawing', 'wordprocessingDrawing')}` : space)
const full = (name: string, names: Names, element: boolean): string => {
  const at = name.indexOf(':')
  if (at < 0) return element ? `${names.get('') ?? ''}|${name}` : name
  const prefix = name.slice(0, at)
  return `${prefix === 'xml' ? 'xml' : names.get(prefix) ?? `unknown prefix ${prefix}`}|${name.slice(at + 1)}`
}
const lists: ReadonlySet<string> = new Set(['Ignorable', 'MustUnderstand', 'Requires', 'ProcessContent'].flatMap((n) => [n, `http://schemas.openxmlformats.org/markup-compatibility/2006|${n}`]))
const meant = (name: string, value: string, names: Names): string => (lists.has(name) ? value.split(/\s+/).filter(Boolean).map((p) => names.get(p) ?? `unknown prefix ${p}`).toSorted().join(' ') : value)
const printed = (name: string, attributes: ReadonlyMap<string, string>, children: readonly PlainNode[]): string =>
  `<${name}${[...attributes].toSorted(([a], [b]) => (a < b ? -1 : 1)).map(([n, v]) => ` ${n}=${JSON.stringify(v)}`).join('')}>${children.map((c) => (typeof c === 'string' ? JSON.stringify(c) : c.print)).join('')}</>`

class Children {
  readonly #all: PlainNode[] = []
  get all(): readonly PlainNode[] { return this.#all }
  add(node: PlainNode): void {
    const last = this.#all.at(-1)
    if (typeof node === 'string' && typeof last === 'string') this.#all[this.#all.length - 1] = last + node
    else this.#all.push(node)
  }
}
interface Open { readonly tag: string; readonly name: string; readonly names: Names; readonly attributes: ReadonlyMap<string, string>; readonly children: Children }
const token = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[([\s\S]*?)\]\]>|<!DOCTYPE[^>]*>|<\/([^\s>]+)\s*>|<([^\s/>]+)((?:\s+[^\s=]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|[^<]+/gy
export type Relations = ReadonlyMap<string, string>
const relation = /\/relationships\||^urn:schemas-microsoft-com:office:office\|relid$/
function opened(tag: string, text: string, outside: Names, relations: Relations): Open {
  const raw = [...text.matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)].map((m) => [m[1] ?? '', inValue(m[2] ?? m[3] ?? '')] as const)
  const own = raw.filter(([n]) => n === 'xmlns' || n.startsWith('xmlns:')), names = own.length === 0 ? outside : new Map([...outside, ...own.map(([n, v]) => [n.slice(6), inBothEditions(v)] as const)])
  return { tag, name: full(tag, names, true), names, attributes: new Map(raw.filter(([n]) => n !== 'xmlns' && !n.startsWith('xmlns:')).map(([n, v]) => { const its = full(n, names, false); return [its, relation.test(its) ? relations.get(v) ?? `no relation ${v}` : meant(its, v, names)] })), children: new Children() }
}
const closed = ({ name, attributes, children: { all } }: Open): PlainElement => ({ name, attributes, children: all, print: printed(name, attributes, all) })
export function plainXml(bytes: Uint8Array, relations: Relations = new Map()): PlainElement | undefined {
  const wide = (bytes[0] === 0xff && bytes[1] === 0xfe) || (bytes[0] === 0xfe && bytes[1] === 0xff), text = new TextDecoder(wide ? (bytes[0] === 0xff ? 'utf-16le' : 'utf-16be') : 'utf-8').decode(bytes).replaceAll('\r\n', '\n')
  const top: Open = { tag: '', name: '', names: new Map(), attributes: new Map(), children: new Children() }, stack: Open[] = [top]
  let at = 0
  for (const m of text.matchAll(token)) {
    at = m.index + m[0].length
    const here = stack.at(-1) ?? top, [all, data, end, tag, attributes, alone] = m
    if (end !== undefined) {
      if (here === top || here.tag !== end) return undefined
      stack.pop()
      ;(stack.at(-1) ?? top).children.add(closed(here))
    } else if (tag !== undefined) {
      const next = opened(tag, attributes ?? '', here.names, relations)
      if (alone === '/') here.children.add(closed(next)); else stack.push(next)
    } else if (data !== undefined) here.children.add(data)
    else if (!all.startsWith('<') && (here !== top || all.trim() !== '')) here.children.add(read(all))
  }
  const [root, ...more] = top.children.all
  return at !== text.length || stack.length > 1 || more.length > 0 || typeof root === 'string' ? undefined : root
}
