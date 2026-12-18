import { unescape } from '../xml/read.ts'

export interface Span { readonly from: number; readonly to: number }
const nothing = { from: 0, to: 0 } as const
const quote = 34, slash = 47, close = 62, open = 60, equals = 61

export function lettersToNumber(text: string, from: number, to: number): number {
  let n = 0
  for (let i = from; i < to; i++) {
    const c = text.charCodeAt(i) | 32
    if (c < 97 || c > 122) break
    n = n * 26 + c - 96
  }
  return n
}
function digits(text: string, from: number, to: number): number {
  let n = 0
  for (let i = from; i < to; i++) {
    const c = text.charCodeAt(i)
    if (c >= 48 && c <= 57) n = n * 10 + c - 48
  }
  return n
}

export class SheetRows {
  readonly text: string
  readonly start: number
  readonly end: number
  #at: number
  #inRow = false
  #row = 0
  #column = 0
  #from = 0
  #tagEnd = 0
  #cellEnd = 0
  #rowFrom = 0
  #rowTagEnd = 0
  #style = 0
  #styled = false
  #type = ''
  #meta = 0
  #extra = false
  #formulaTag: Span = nothing
  #formula: Span | undefined
  #value: Span | undefined
  #inline: Span | undefined

  constructor(text: string) {
    this.text = text
    const tag = text.search(/<sheetData[\s/>]/), tagEnd = tag < 0 ? -1 : text.indexOf('>', tag)
    const empty = tag >= 0 && text.charCodeAt(tagEnd - 1) === slash, end = tag < 0 || empty ? -1 : text.lastIndexOf('</sheetData>')
    this.start = tag < 0 ? text.length : tagEnd + 1
    this.end = end < 0 ? this.start : end
    this.#at = this.start
  }
  get row(): number { return this.#row }
  get column(): number { return this.#column }
  get style(): number { return this.#style }
  get styled(): boolean { return this.#styled }
  get type(): string { return this.#type }
  get meta(): number { return this.#meta }
  get extra(): boolean { return this.#extra }
  get from(): number { return this.#from }
  get to(): number { return this.#cellEnd }
  get tagEnd(): number { return this.#tagEnd }
  get rowTag(): string { return this.text.slice(this.#rowFrom, this.#rowTagEnd) }
  get rowFrom(): number { return this.#rowFrom }
  get formulaTag(): string | undefined { return this.#formula === undefined ? undefined : this.text.slice(this.#formulaTag.from, this.#formulaTag.to) }
  get formula(): string | undefined { return this.#formula === undefined ? undefined : unescape(this.text.slice(this.#formula.from, this.#formula.to)) }
  get plainFormula(): boolean { return this.#formulaTag.to - this.#formulaTag.from === 3 }
  get hasFormula(): boolean { return this.#formula !== undefined }
  get value(): string | undefined { return this.#value === undefined ? undefined : unescape(this.text.slice(this.#value.from, this.#value.to)) }
  get inline(): string | undefined { return this.#inline === undefined ? undefined : this.text.slice(this.#inline.from, this.#inline.to) }

  next(): 'row' | 'cell' | 'end' {
    const { text, end } = this
    for (;;) {
      const tag = text.indexOf('<', this.#at)
      if (tag < 0 || tag >= end) return 'end'
      const c = text.charCodeAt(tag + 1)
      if (c === slash) { this.#inRow = false; this.#at = text.indexOf('>', tag) + 1; continue }
      if (c === 99 && this.#inRow) { this.#readCell(tag); return 'cell' }
      if (c === 114) { this.#readRow(tag); return 'row' }
      this.#at = text.indexOf('>', tag) + 1
      if (this.#at === 0) return 'end'
    }
  }

  #readRow(tag: number): void {
    const text = this.text
    let i = tag + 4
    this.#rowFrom = tag
    this.#row++
    this.#column = 0
    for (;;) {
      const c = text.charCodeAt(i)
      if (c === close) { this.#inRow = true; break }
      if (c === slash) { this.#inRow = false; i++; break }
      if (c <= 32) { i++; continue }
      if (i >= this.end) break
      const is = text.indexOf('=', i), from = is + 2, to = text.indexOf(text.charAt(is + 1), from)
      if (is - i === 1 && c === 114) this.#row = digits(text, from, to)
      i = to + 1
    }
    this.#rowTagEnd = i + 1
    this.#at = i + 1
  }

  #readCell(tag: number): void {
    const text = this.text
    let i = tag + 2
    this.#from = tag
    this.#column++
    this.#style = 0
    this.#styled = false
    this.#type = ''
    this.#meta = 0
    this.#extra = false
    this.#formula = undefined
    this.#formulaTag = nothing
    this.#value = undefined
    this.#inline = undefined
    for (;;) {
      const c = text.charCodeAt(i)
      if (c === close) break
      if (c === slash) { this.#tagEnd = i + 2; this.#cellEnd = i + 2; this.#at = i + 2; return }
      if (c <= 32) { i++; continue }
      if (i >= this.end) break
      let is = i
      while (text.charCodeAt(is) !== equals && is < this.end) is++
      const mark = text.charCodeAt(is + 1), from = is + 2
      let to = from
      while (text.charCodeAt(to) !== mark && to < this.end) to++
      const long = text.charCodeAt(is - 1) <= 32 ? text.slice(i, is).trim().length : is - i
      if (long === 1) {
        if (c === 114) this.#column = lettersToNumber(text, from, to)
        else if (c === 115) { this.#style = digits(text, from, to); this.#styled = true }
        else if (c === 116) this.#type = text.slice(from, to)
      } else if (long === 2 && c === 99) this.#meta = digits(text, from, to)
      else this.#extra = true
      i = to + 1
      if (mark !== quote && mark !== 39) break
    }
    this.#tagEnd = i + 1
    this.#at = i + 1
    this.#readInside()
  }

  #readInside(): void {
    const text = this.text
    for (;;) {
      const tag = text.indexOf('<', this.#at)
      if (tag < 0 || tag >= this.end) { this.#cellEnd = this.end; this.#at = this.end; return }
      const c = text.charCodeAt(tag + 1)
      if (c === slash) { this.#cellEnd = text.indexOf('>', tag) + 1; this.#at = this.#cellEnd; return }
      const tagEnd = text.indexOf('>', tag) + 1, empty = text.charCodeAt(tagEnd - 2) === slash
      const name = text.slice(tag + 1, tag + 3), long = name === 'is' ? 2 : 1
      const from = tagEnd, to = empty ? tagEnd : name === 'f>' || name === 'f ' || name === 'v>' || name === 'v ' ? text.indexOf('<', tagEnd) : this.#closing(tag, tagEnd)
      const span = { from, to }
      if (c === 102) { this.#formula = span; this.#formulaTag = { from: tag, to: tagEnd } }
      else if (c === 118) this.#value = span
      else if (long === 2) this.#inline = span
      else this.#extra = true
      this.#at = empty ? tagEnd : text.indexOf('>', to) + 1
    }
  }
  #closing(tag: number, tagEnd: number): number {
    let i = tag + 1
    while (i < tagEnd && inName(this.text.charCodeAt(i))) i++
    const at = this.text.indexOf(`</${this.text.slice(tag + 1, i)}>`, tagEnd)
    return at < 0 ? this.end : at
  }
}
const inName = (c: number): boolean => c > 32 && c !== slash && c !== close && c !== open
