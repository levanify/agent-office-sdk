import { isRefusal, refuse, type Refusal } from '@office/core'

export type Value =
  | number
  | string
  | { readonly kind: 'array'; readonly items: readonly Value[] }
  | { readonly kind: 'dictionary'; readonly fields: Dictionary }
export type Dictionary = ReadonlyMap<string, Value>
export interface PdfObject {
  readonly fields: Dictionary
  readonly stream?: Uint8Array
}
export type Resolve = (ref: Value | undefined) => PdfObject | Refusal
export const invalid = () => refuse('invalid', 'The PDF cross-reference table, object or stream length is invalid')
export const unsupported = () =>
  refuse(
    'unsupported',
    'This reader needs unencrypted PDF objects with a single classic cross-reference table and supported streams',
  )
export const reference = (v: Value | undefined): string | undefined =>
  typeof v === 'string' && /^\d+ \d+ R$/.test(v) ? v : undefined
export function latin(bytes: Uint8Array): string {
  let text = ''
  for (let i = 0; i < bytes.length; i += 8192) text += String.fromCharCode(...bytes.subarray(i, i + 8192))
  return text
}

class Reader {
  readonly source: string
  #at: number
  #remaining = 65536
  constructor(source: string, at: number) {
    this.source = source
    this.#at = at
  }

  get at(): number {
    return this.#at
  }
  advance(length: number): void {
    this.#at += length
  }
  take(pattern: RegExp): string | undefined {
    pattern.lastIndex = this.#at
    const match = pattern.exec(this.source)
    if (match === null) return undefined
    this.#at = pattern.lastIndex
    return match[0]
  }
  space(): void {
    this.take(/(?:[\0\t\n\f\r ]+|%[^\r\n]*)+/y)
  }
  value(depth = 0, uri = false): Value | Refusal {
    if (depth > 32 || --this.#remaining < 0) return unsupported()
    this.space()
    if (this.take(/<</y) !== undefined) {
      const fields = new Map<string, Value>()
      for (;;) {
        this.space()
        if (this.take(/>>/y) !== undefined) return { kind: 'dictionary', fields }
        const key = this.take(/\/[\w.-]+/y)
        if (key === undefined || fields.has(key)) return invalid()
        const value = this.value(depth + 1, key === '/URI')
        if (isRefusal(value)) return value
        fields.set(key, value)
      }
    }
    if (this.take(/\[/y) !== undefined) {
      const list: Value[] = []
      for (;;) {
        this.space()
        if (this.take(/\]/y) !== undefined) return { kind: 'array', items: list }
        const value = this.value(depth + 1)
        if (isRefusal(value)) return value
        list.push(value)
      }
    }
    const literal = uri
      ? this.take(/\((?:[\x20-\x27\x2a-\x5b\x5d-\x7e]|\\[()\\]){0,2000}\)/y)
      : this.take(/\((?:[\x20-\x27\x2a-\x5b\x5d-\x7e]|\\[()\\]){0,200}\)/y)
    if (literal !== undefined) return literal
    const hex = this.take(/<[a-fA-F0-9]{0,804}>/y)
    if (hex !== undefined) return hex
    const name = this.take(/\/[\w.-]+/y)
    if (name !== undefined) return name
    const ref = this.take(/\d{1,10}\s+\d{1,5}\s+R\b/y)
    if (ref !== undefined) return ref.replaceAll(/\s+/g, ' ')
    const number = this.take(/[+-]?(?:\d+\.?\d*|\.\d+)/y)
    return number === undefined || !Number.isFinite(Number(number)) ? unsupported() : Number(number)
  }
}

export type ObjectBody = Uint8Array | { readonly generation: number }
export interface ObjectFile {
  readonly root: string
  readonly resolve: Resolve
  readonly bytes: Uint8Array
  readonly trailer: Dictionary
  readonly count: number
  readonly free: ReadonlyMap<number, number>
  readonly raw: (ref: string) => Uint8Array | undefined
}

export function openObjects(input: Uint8Array): ObjectFile | Refusal {
  if (!(input instanceof Uint8Array) || input.length < 20) return invalid()
  if (input.length > 16 * 1024 * 1024) return unsupported()
  const bytes = new Uint8Array(input),
    source = latin(bytes)
  const end = /startxref\s+(\d{1,10})\s+%%EOF\s*$/.exec(source.slice(-1024))
  if (!source.startsWith('%PDF-') || end === null) return invalid()
  const start = Number(end[1]),
    reader = new Reader(source, start)
  if (reader.take(/xref\s+/y) === undefined) return unsupported()
  const offsets = new Map<string, number>()
  const seen = new Set<number>(),
    free = new Map<number, number>()
  let budget = 50000
  while (reader.take(/trailer\b/y) === undefined) {
    const first = Number(reader.take(/\d{1,10}\s+/y)),
      count = Number(reader.take(/\d{1,10}\s+/y))
    if (!Number.isInteger(first) || !Number.isInteger(count) || count < 1 || count > budget) return invalid()
    budget -= count
    for (let i = 0; i < count; i++) {
      const entry = reader.take(/\d{10} \d{5} [nf]\s+/y)
      const id = first + i
      if (entry === undefined || seen.has(id)) return invalid()
      seen.add(id)
      const generation = Number(entry.slice(11, 16))
      if (generation > 65535) return invalid()
      if (entry[17] === 'f') {
        if (id !== 0) free.set(id, generation)
        continue
      }
      const key = `${id} ${generation} R`,
        offset = Number(entry.slice(0, 10))
      if (id === 0 || offset >= start) return invalid()
      offsets.set(key, offset)
    }
  }
  const trailer = reader.value()
  if (isRefusal(trailer)) return trailer
  if (typeof trailer !== 'object' || trailer.kind !== 'dictionary') return invalid()
  if (trailer.fields.has('/Encrypt') || trailer.fields.has('/Prev') || trailer.fields.has('/XRefStm'))
    return unsupported()
  const root = reference(trailer.fields.get('/Root'))
  if (root === undefined) return invalid()
  const objects = new Map<string, PdfObject>(),
    raw = new Map<string, Uint8Array>()
  const resolve: Resolve = (value) => {
    const ref = reference(value)
    if (ref === undefined) return unsupported()
    const known = objects.get(ref)
    if (known !== undefined) return known
    const offset = offsets.get(ref)
    if (offset === undefined) return invalid()
    const object = new Reader(source, offset)
    if (object.take(/\d+\s+\d+\s+obj\b/y)?.replaceAll(/\s+/g, ' ') !== ref.slice(0, -1) + 'obj') return invalid()
    const valueAtOffset = object.value()
    if (isRefusal(valueAtOffset)) return valueAtOffset
    if (typeof valueAtOffset !== 'object' || valueAtOffset.kind !== 'dictionary') return unsupported()
    const { fields } = valueAtOffset
    object.space()
    let result: PdfObject = { fields }
    if (object.take(/stream\r?\n/y) !== undefined) {
      const n = fields.get('/Length')
      if (typeof n !== 'number' || !Number.isSafeInteger(n) || n < 0 || object.at + n > start) return invalid()
      result = { fields, stream: bytes.subarray(object.at, object.at + n) }
      object.advance(n)
      if (object.take(/(?:\r\n?|\n)?endstream\b/y) === undefined) return invalid()
      object.space()
    }
    if (object.take(/endobj\b/y) === undefined || object.at > start) return invalid()
    raw.set(ref, bytes.subarray(offset, object.at))
    objects.set(ref, result)
    return result
  }
  return {
    root,
    resolve,
    trailer: trailer.fields,
    count: offsets.size + free.size,
    free,
    raw: (ref) => raw.get(ref),
    bytes,
  }
}

export function dictionary(value: Value | undefined, resolve: Resolve): Dictionary | Refusal {
  if (typeof value === 'object' && value.kind === 'dictionary') return value.fields
  const object = resolve(value)
  return isRefusal(object) ? object : object.fields
}
