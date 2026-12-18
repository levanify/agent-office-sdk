import type { Attributes, Element, Node } from './element.ts'

const named: ReadonlyMap<string, string> = new Map([['amp', '&'], ['lt', '<'], ['gt', '>'], ['quot', '"'], ['apos', "'"]])
export class BrokenXml extends Error {}

function entity(whole: string, inside: string): string {
  if (inside.startsWith('#')) {
    const code = inside.startsWith('#x') || inside.startsWith('#X') ? Number.parseInt(inside.slice(2), 16) : Number.parseInt(inside.slice(1), 10)
    return Number.isInteger(code) && code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : ''
  }
  return named.get(inside) ?? whole
}
export const unescape = (text: string): string => (text.includes('&') ? text.replace(/&([#\w]+);/g, entity) : text)

class Open implements Element {
  readonly name: string
  readonly attributes: Attributes
  readonly #children: Node[] = []
  constructor(name: string, attributes: Attributes) {
    this.name = name
    this.attributes = attributes
  }
  get children(): readonly Node[] { return this.#children }
  add(node: Node): void { this.#children.push(node) }
  done(): Element { return { name: this.name, attributes: this.attributes, children: this.#children.map((c) => (c instanceof Open ? c.done() : c)) } }
}

function attributesIn(text: string, from: number): { readonly attributes: Attributes; readonly end: number; readonly closed: boolean } {
  const attributes: Record<string, string> = {}
  let i = from
  for (;;) {
    while (text.charCodeAt(i) <= 32) i++
    const c = text[i]
    if (c === '>') return { attributes, end: i + 1, closed: false }
    if (c === '/') return { attributes, end: i + 2, closed: true }
    if (c === undefined) throw new BrokenXml('The file ends inside a tag')
    const equals = text.indexOf('=', i)
    if (equals < 0) throw new BrokenXml('An attribute has no value')
    const name = text.slice(i, equals).trim()
    let quote = equals + 1
    while (text.charCodeAt(quote) <= 32) quote++
    const mark = text[quote]
    if (mark !== '"' && mark !== "'") throw new BrokenXml(`The attribute ${name.slice(0, 40)} has no quotes`)
    const end = text.indexOf(mark, quote + 1)
    if (end < 0) throw new BrokenXml(`The attribute ${name.slice(0, 40)} never ends`)
    attributes[name] = unescape(text.slice(quote + 1, end))
    i = end + 1
  }
}

const deepest = 1_000
export function readXml(text: string): Element {
  const stack: Open[] = []
  let root: Open | undefined
  let i = text.charCodeAt(0) === 0xfeff ? 1 : 0
  const add = (node: Node): void => { stack.at(-1)?.add(node) }
  while (i < text.length) {
    const tag = text.indexOf('<', i)
    if (tag < 0) break
    if (tag > i && stack.length > 0) add(unescape(text.slice(i, tag)))
    const next = text[tag + 1]
    if (next === '?') { i = after(text, '?>', tag); continue }
    if (next === '!') {
      if (text.startsWith('<![CDATA[', tag)) {
        const end = text.indexOf(']]>', tag)
        if (end < 0) throw new BrokenXml('A block of text never ends')
        add(text.slice(tag + 9, end))
        i = end + 3
        continue
      }
      if (text.startsWith('<!DOCTYPE', tag)) throw new BrokenXml('A file with its own definitions is not accepted')
      i = after(text, '-->', tag)
      continue
    }
    if (next === '/') {
      const end = text.indexOf('>', tag), name = text.slice(tag + 2, end).trim(), open = stack.pop()
      if (open === undefined || open.name !== name) throw new BrokenXml(`</${name.slice(0, 40)}> closes something that is not open`)
      i = end + 1
      continue
    }
    let end = tag + 1
    for (let c = text.charCodeAt(end); c > 32 && c !== 47 && c !== 62; c = text.charCodeAt(end)) end++
    const name = text.slice(tag + 1, end), read = attributesIn(text, end)
    const open = new Open(name, read.attributes)
    if (stack.length === 0) {
      if (root !== undefined) throw new BrokenXml('The file has two roots')
      root = open
    } else add(open)
    if (!read.closed) stack.push(open)
    if (stack.length > deepest) throw new BrokenXml('This file is nested deeper than any program writes')
    i = read.end
  }
  if (root === undefined || stack.length > 0) throw new BrokenXml('The file ends too early')
  return root.done()
}
function after(text: string, mark: string, from: number): number {
  const end = text.indexOf(mark, from)
  if (end < 0) throw new BrokenXml('The file ends too early')
  return end + mark.length
}
