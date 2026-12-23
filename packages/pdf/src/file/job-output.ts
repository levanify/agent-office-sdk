import { isRefusal, refuse, type Refusal } from '@office/core'
import { invalid, unsupported, type Dictionary, type Value } from './objects.ts'
import { literal } from './inserted-pages.ts'
import { outlineObjects } from './outlines.ts'
import type { Bookmark } from '../model/outline.ts'
import { writeObjects } from './save-pdf.ts'

const bytes = (text: string) => Uint8Array.from(text, (c) => c.charCodeAt(0))
export const full = () => refuse('unsupported', 'Use at most 512 pages and a PDF output no larger than 16 MiB')
class Names {
  readonly #used = new Set<string>()
  take(name: string, marker = '_') {
    const used = this.#used
    let next = name
    for (let i = 2; used.has(next); i++) {
      const tail = marker + i
      next = name.slice(0, 64 - tail.length) + tail
    }
    used.add(next)
    return next
  }
}
export class Output {
  readonly #pages: { readonly id: string }[] = []
  readonly #lineage: { readonly source: number; readonly page: string }[] = []
  readonly #marks: Bookmark[] = []
  readonly #fields: string[] = []
  readonly destinations = new Map<string, Value>()
  readonly names = new Names()
  readonly anchors = new Names()
  readonly placements = new Names()
  readonly images = new Map<string, string>()
  readonly #bodies: Uint8Array[] = [new Uint8Array(), new Uint8Array()]
  #remaining = 16 * 1024 * 1024
  #omitted = 0
  omitLink() {
    this.#omitted++
  }
  addField(id: string) {
    this.#fields.push(id)
  }
  addMark(mark: Bookmark) {
    this.#marks.push(mark)
  }
  get count() {
    return this.#pages.length
  }
  addPage(id: string, source: number, page: string) {
    this.#pages.push({ id })
    this.#lineage.push({ source, page })
    return this.count
  }
  reserve() {
    this.#bodies.push(new Uint8Array())
    return this.#bodies.length + ' 0 R'
  }
  #body(id: string, text: string): Refusal | undefined {
    const body = id.slice(0, -1) + 'obj\n' + text + '\nendobj'
    this.#remaining -= body.length
    if (this.#remaining < 0 || this.#bodies.length >= 50000) return full()
    const encoded = new Uint8Array(body.length)
    for (let i = 0; i < body.length; i++) encoded[i] = body.charCodeAt(i)
    this.#bodies[Number.parseInt(id, 10) - 1] = encoded
    return undefined
  }
  write(id: string, fields: Dictionary, stream?: string) {
    const text = literal({ kind: 'dictionary', fields })
    if (text === undefined) return unsupported()
    return this.#body(id, stream === undefined ? text : text + '\nstream\n' + stream + '\nendstream')
  }
  finish() {
    if (
      this.#pages.length === 0 ||
      this.#marks.length > 512 ||
      this.#fields.length > 512 ||
      this.destinations.size > 4096
    )
      return full()
    const catalog = new Map<string, Value>([
      ['/Type', '/Catalog'],
      ['/Pages', '2 0 R'],
    ])
    if (this.destinations.size > 0) catalog.set('/Dests', { kind: 'dictionary', fields: this.destinations })
    if (this.#fields.length > 0)
      catalog.set('/AcroForm', {
        kind: 'dictionary',
        fields: new Map([['/Fields', { kind: 'array', items: this.#fields }]]),
      })
    if (this.#marks.length > 0) {
      const first = this.#bodies.length + 1
      catalog.set('/Outlines', first + ' 0 R')
      for (const text of outlineObjects(this.#marks, this.#pages, first)) {
        const problem = this.#body(this.reserve(), text)
        if (problem !== undefined) return problem
      }
    }
    const root =
      this.write('1 0 R', catalog) ??
      this.write(
        '2 0 R',
        new Map<string, Value>([
          ['/Type', '/Pages'],
          ['/Count', this.#pages.length],
          ['/Kids', { kind: 'array', items: this.#pages.map((page) => page.id) }],
        ]),
      )
    if (root !== undefined) return root
    if (this.#bodies.some((body) => body.length === 0)) return invalid()
    const pdf = writeObjects({ root: '1 0 R', bytes: bytes('%PDF-1.7') }, this.#bodies)
    return isRefusal(pdf) ? pdf : { bytes: pdf, lineage: this.#lineage, omitted: this.#omitted }
  }
}
