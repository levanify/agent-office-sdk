import { BrokenXml, unescape } from './read.ts'

const quote = 34, apostrophe = 39, slash = 47, less = 60, equals = 61, close = 62, deepest = 1_000, few = 24
const blank = (c: number): boolean => c <= 32
const endsName = (c: number): boolean => c !== c || c <= 32 || c === quote || c === 38 || c === apostrophe || c === slash || (c >= less && c <= close)
const said = (text: string, from: number, to: number): string => text.slice(from, Math.min(to, from + 40))

class Scan {
  readonly #text: string
  #sign: number
  constructor(text: string) { this.#text = text; this.#sign = text.indexOf('&') }
  nameEnd(from: number): number {
    let end = from
    while (!endsName(this.#text.charCodeAt(end))) end++
    if (end === from) throw new BrokenXml('A name is missing in a tag')
    return end
  }
  past(from: number): number { let i = from; while (blank(this.#text.charCodeAt(i))) i++; return i }
  behind(mark: string, from: number): number {
    const at = this.#text.indexOf(mark, from)
    if (at < 0) throw new BrokenXml('The file ends too early')
    return at + mark.length
  }
  words(from: number, to: number): void {
    if (this.#sign < 0 || this.#sign >= to) return
    if (this.#sign < from) this.#sign = this.#text.indexOf('&', from)
    if (this.#sign < 0 || this.#sign >= to) return
    unescape(this.#text.slice(from, to))
    this.#sign = this.#text.indexOf('&', to)
  }
  same(a: number, b: number, length: number): boolean {
    for (let i = 0; i < length; i++) if (this.#text.charCodeAt(a + i) !== this.#text.charCodeAt(b + i)) return false
    return true
  }
  isAmong(names: readonly number[], start: number, length: number): boolean {
    for (let n = 0; n < names.length; n += 2) if (names[n + 1] === length && this.same(names[n] ?? 0, start, length)) return true
    return false
  }
  tagEnd(from: number): number {
    const text = this.#text, names: number[] = [], many = new Set<string>()
    for (let i = from; ;) {
      const start = this.past(i), c = text.charCodeAt(start)
      if (c === close) return start + 1
      if (c === slash && text.charCodeAt(start + 1) === close) return start + 2
      if (start >= text.length) throw new BrokenXml('The file ends inside a tag')
      const end = this.nameEnd(start), is = this.past(end), open = this.past(is + 1), mark = text.charCodeAt(open)
      if (text.charCodeAt(is) !== equals) throw new BrokenXml(`The attribute ${said(text, start, end)} has no value`)
      if (mark !== quote && mark !== apostrophe) throw new BrokenXml(`The attribute ${said(text, start, end)} has no quotes`)
      const last = text.indexOf(mark === quote ? '"' : "'", open + 1)
      if (last < 0) throw new BrokenXml(`The attribute ${said(text, start, end)} never ends`)
      if (names.length < few ? this.isAmong(names, start, end - start) : many.size === many.add(text.slice(start, end)).size) throw new BrokenXml(`The attribute ${said(text, start, end)} stands twice in one tag`)
      if (start === i) throw new BrokenXml(`The attribute ${said(text, start, end)} stands where it cannot stand`)
      if (names.length < few) { names.push(start, end - start); if (names.length === few) for (let n = 0; n < few; n += 2) many.add(text.slice(names[n] ?? 0, (names[n] ?? 0) + (names[n + 1] ?? 0))) }
      this.words(open + 1, last)
      i = last + 1
    }
  }
}

export function checkWhole(text: string): void {
  const scan = new Scan(text), from: number[] = [], to: number[] = []
  let i = text.charCodeAt(0) === 0xfeff ? 1 : 0, roots = 0
  const between = (start: number, end: number): void => {
    if (from.length > 0) scan.words(start, end)
    else if (scan.past(start) < end) throw new BrokenXml('There is text outside the root')
  }
  for (;;) {
    const tag = text.indexOf('<', i)
    if (tag < 0) { if (i < text.length) between(i, text.length); break }
    if (tag > i) between(i, tag)
    const next = text.charCodeAt(tag + 1)
    if (next === 63) { i = scan.behind('?>', tag); continue }
    if (next === 33) {
      if (text.startsWith('<![CDATA[', tag) && from.length > 0) { i = scan.behind(']]>', tag); continue }
      if (!text.startsWith('<!--', tag)) throw new BrokenXml(text.startsWith('<!DOCTYPE', tag) ? 'A file with its own definitions is not accepted' : 'There is text outside the root')
      i = scan.behind('-->', tag + 4)
      continue
    }
    if (next === slash) {
      const end = scan.nameEnd(tag + 2), start = from.pop(), stop = to.pop(), last = scan.past(end)
      if (start === undefined || stop === undefined || stop - start !== end - tag - 2 || !scan.same(start, tag + 2, stop - start) || text.charCodeAt(last) !== close) throw new BrokenXml(`</${said(text, tag + 2, end)}> closes something that is not open`)
      i = last + 1
      continue
    }
    const end = scan.nameEnd(tag + 1)
    if (from.length === 0 && ++roots > 1) throw new BrokenXml('The file has two roots')
    i = scan.tagEnd(end)
    if (text.charCodeAt(i - 2) === slash) continue
    from.push(tag + 1)
    to.push(end)
    if (from.length > deepest) throw new BrokenXml('This file is nested deeper than any program writes')
  }
  if (roots === 0 || from.length > 0) throw new BrokenXml('The file ends too early')
}
