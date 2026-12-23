import { isRefusal, type Refusal } from '@office/core'
import { invalid, latin, reference, unsupported, type Dictionary, type ObjectFile, type Value } from './objects.ts'
import { literal } from './inserted-pages.ts'
import type { Output } from './job-output.ts'

const reserved: ReadonlySet<string> = new Set([
  '/Page',
  '/Pages',
  '/Catalog',
  '/Outlines',
  '/ObjStm',
  '/Action',
  '/Filespec',
  '/EmbeddedFile',
  '/Sig',
])
const forbidden: ReadonlySet<string> = new Set([
  '/AA',
  '/OpenAction',
  '/JS',
  '/JavaScript',
  '/Launch',
  '/EmbeddedFiles',
  '/RichMediaContent',
  '/XFA',
  '/Perms',
  '/ByteRange',
])
export class Resources {
  readonly #file: ObjectFile
  readonly #out: Output
  readonly #numbers = new Map<string, string>()
  readonly #queue = new Set<string>()
  readonly #updates = new Map<string, Dictionary>()
  readonly #placements = new Map<string, string>()
  readonly #streams = new Set<string>()
  #remaining: number
  constructor(file: ObjectFile, out: Output, selected: ReadonlyMap<string, string>) {
    this.#file = file
    this.#remaining = file.bytes.length
    this.#out = out
    for (const [id, next] of selected) this.#numbers.set(id, next)
  }
  annotation(ref: string, content: Dictionary) {
    this.#updates.set(ref, content)
  }
  pictures(fields: Dictionary) {
    const pictures = fields.get('/AOImages')
    if (typeof pictures !== 'object' || pictures.kind !== 'array') return undefined
    const stream = reference(fields.get('/Contents'))
    if (stream === undefined) return unsupported()
    this.#streams.add(stream)
    for (const item of pictures.items) {
      const name = typeof item === 'object' && item.kind === 'array' ? item.items[0] : undefined
      if (typeof name !== 'string') return invalid()
      if (this.#placements.has(name)) return invalid()
      const id = this.#out.placements.take(name.slice(1), 'M')
      this.#placements.set(name, '/' + id)
    }
    return undefined
  }
  id(ref: string) {
    const known = this.#numbers.get(ref)
    if (known !== undefined) return known
    const object = this.#file.resolve(ref)
    if (isRefusal(object)) return object
    const raw = this.#file.raw(ref)
    if (raw === undefined) return invalid()
    this.#remaining -= raw.length
    if (this.#remaining < 0) return invalid()
    const type = object.fields.get('/Type')
    if (typeof type === 'string' && reserved.has(type)) return unsupported()
    if (type === '/Annot' && !this.#updates.has(ref)) return unsupported()
    const image =
      object.fields.get('/Subtype') === '/Image' && object.stream !== undefined
        ? literal({ kind: 'dictionary', fields: object.fields }) + '\n' + latin(object.stream)
        : undefined
    if (image !== undefined) {
      const shared = this.#out.images.get(image)
      if (shared !== undefined) {
        this.#numbers.set(ref, shared)
        return shared
      }
    }
    const mapped = this.#out.reserve()
    if (image !== undefined) this.#out.images.set(image, mapped)
    this.#numbers.set(ref, mapped)
    this.#queue.add(ref)
    return mapped
  }
  #value(item: Value, pictures: boolean): Value | Refusal {
    if (typeof item === 'number') return item
    if (typeof item === 'string') {
      const ref = reference(item)
      return ref === undefined ? (pictures ? (this.#placements.get(item) ?? item) : item) : this.id(ref)
    }
    if (item.kind === 'dictionary') {
      const fields = this.dictionary(item.fields, pictures)
      return isRefusal(fields) ? fields : { kind: 'dictionary', fields }
    }
    const items: Value[] = []
    for (const value of item.items) {
      const next = this.#value(value, pictures)
      if (isRefusal(next)) return next
      items.push(next)
    }
    return { kind: 'array', items }
  }
  dictionary(source: Dictionary, pictures = false) {
    const fields = new Map<string, Value>()
    for (const [key, value] of source) {
      if (forbidden.has(key)) return unsupported()
      const next = this.#value(value, pictures)
      if (isRefusal(next)) return next
      fields.set(pictures ? (this.#placements.get(key) ?? key) : key, next)
    }
    return fields
  }
  flush() {
    for (const ref of this.#queue) {
      const obj = this.#file.resolve(ref)
      if (isRefusal(obj)) return obj
      const id = this.#numbers.get(ref)
      if (id === undefined) return invalid()
      const fields = this.dictionary(this.#updates.get(ref) ?? obj.fields)
      if (isRefusal(fields)) return fields
      let stream = obj.stream === undefined ? undefined : latin(obj.stream)
      if (this.#streams.has(ref) && stream !== undefined) {
        stream = stream.replaceAll(/\/i_[a-zA-Z0-9]+/g, (name) => this.#placements.get(name) ?? name)
        fields.set('/Length', stream.length)
      }
      const err = this.#out.write(id, fields, stream)
      if (err !== undefined) return err
    }
    return undefined
  }
}
