import { elementsOf, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { readBlockId, type BlockId } from '../model/ids.ts'
import { idOf } from '../model/tree.ts'

export type Where = 'body' | 'edge' | 'note'
export interface Flow { readonly where: Where; readonly key: string; readonly ids: readonly BlockId[]; readonly at: ReadonlyMap<string, number> }

export class ParagraphOrder {
  #of: { readonly doc: DocReader; readonly version: number } | undefined
  #hidden: ReadonlyMap<string, string> | undefined
  #flows: ReadonlyMap<string, Flow> = new Map()
  #before: ReadonlyMap<string, Flow> = new Map()
  readonly #inside = new WeakMap<Element, readonly BlockId[]>()
  #keep(doc: DocReader, key: string, make: () => Flow): Flow {
    if (this.#of?.doc !== doc || this.#of.version !== doc.version) { this.#of = { doc, version: doc.version }; this.#before = this.#flows; this.#flows = new Map() }
    const known = this.#flows.get(key)
    if (known !== undefined) return known
    const made = make()
    this.#flows = new Map([...this.#flows, [key, made]])
    return made
  }
  #idsIn(doc: DocReader, block: Element): readonly BlockId[] {
    const known = this.#inside.get(block), ids = known ?? doc.paragraphsOf(block).flatMap((p) => idOf(p) ?? [])
    if (known === undefined) this.#inside.set(block, ids)
    return ids
  }
  #flow(doc: DocReader, where: Where, key: string, blocks: readonly Element[]): Flow {
    const all = blocks.flatMap((b) => this.#idsIn(doc, b)), hidden = this.#hidden
    const ids = where === 'body' && hidden !== undefined ? all.filter((id) => !hidden.has(id)) : all, before = this.#before.get(key)
    return before?.where === where && before.ids.length === ids.length && before.ids.every((id, i) => id === ids[i]) ? before : { where, key, ids, at: new Map(ids.map((id, i) => [id, i])) }
  }
  readonly body = (doc: DocReader, hidden?: ReadonlyMap<string, string>): Flow => {
    if (hidden !== this.#hidden) { this.#hidden = hidden; this.#of = undefined }
    return this.#keep(doc, 'body', () => this.#flow(doc, 'body', 'body', doc.body.blocks))
  }
  readonly flowOf = (doc: DocReader, block: string, hidden?: ReadonlyMap<string, string>): Flow | undefined => {
    if (hidden?.has(block) === true) return undefined
    const body = this.body(doc, hidden), known = body.at.has(block) ? body : [...this.#flows.values()].find((f) => f.at.has(block))
    if (known !== undefined) return known
    const id = readBlockId(block), story = id === undefined ? undefined : doc.storyOf(id)
    if (id === undefined || story === undefined) return undefined
    if (story.path !== doc.related('footnotes') && story.path !== doc.related('endnotes')) return this.#keep(doc, story.path, () => this.#flow(doc, 'edge', story.path, story.blocks))
    const [note] = story.pathTo(id), own = note === undefined ? undefined : idOf(note)
    return note === undefined || own === undefined ? undefined : this.#keep(doc, own, () => this.#flow(doc, 'note', own, elementsOf(note)))
  }
}
