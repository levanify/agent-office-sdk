import { Schema } from 'effect'
import {
  child,
  element,
  elementsOf,
  withAttributes,
  withChildren,
  writeXml,
  bytesOfText,
  type Element,
  type Node,
} from '@office/ooxml'
import { UserText } from '@office/core'
import { base64 } from '../model/base64.ts'
import { opensOutside } from '../file/clean-copy.ts'
import type { DocReader } from '../model/doc.ts'
import { PartPath, SlotKey, type BlockId } from '../model/ids.ts'
import { wrappers } from '../model/inline.ts'
import type { Making } from '../model/making.ts'
import type { NotesSeat } from '../model/notes.ts'
import { declared, relationTypes } from '../model/parts.ts'
import type { EdgeKind } from '../model/section-changes.ts'
import { KeptBytes } from '../model/steps.ts'
import { isThrough } from '../model/story.ts'
import { putting } from '../model/targets.ts'
import { idOf, valueOf, withId, withoutIds } from '../model/tree.ts'
import type { Vocabulary } from './vocabulary.ts'
const readSlotKey = Schema.decodeUnknownSync(SlotKey),
  readUserText = Schema.decodeUnknownSync(UserText)

const leftOut: ReadonlySet<string> = new Set([
  'w:proofErr',
  'w:lastRenderedPageBreak',
  'w:commentRangeStart',
  'w:commentRangeEnd',
  'w:commentReference',
  'w:permStart',
  'w:permEnd',
  'w:moveFromRangeStart',
  'w:moveFromRangeEnd',
  'w:moveToRangeStart',
  'w:moveToRangeEnd',
  'w:customXmlPr',
  'w:smartTagPr',
  'w:rsid',
  'w:altChunk',
  'w:subDoc',
])
const opened: ReadonlySet<string> = new Set(['w:smartTag', 'w:customXml'])
const trackedName: ReadonlyMap<string, string> = new Map([
  ['w:moveFrom', 'w:del'],
  ['w:moveTo', 'w:ins'],
])
const byItself = /^_(GoBack|Toc\d|Hlk|office_)/
export const isOwnControl = (e: Element): boolean =>
  e.name === 'w:sdt' && (valueOf(child(e, 'w:sdtPr'), 'w:tag') ?? '').startsWith('office:')
export const nameByPerson = (e: Element): string | undefined => {
  const name = e.name === 'w:bookmarkStart' ? e.attributes['w:name'] : undefined
  return name === undefined || byItself.test(name) ? undefined : name
}
export interface CarriedFrom {
  readonly came: DocReader
  readonly words: Vocabulary
  readonly named: ReadonlySet<string>
  readonly edgeOf: (theirs: string, making: Making) => string | undefined
  readonly notesOf: (making: Making) => NotesSeat
  readonly edgeMade: (theirs: string, own: string, by: Making) => void
  readonly seat: (theirs: BlockId, own: BlockId | undefined) => void
  readonly seatOf: (theirs: BlockId) => BlockId | undefined
  readonly say: (note: string) => void
}
const sameBytes = (a: Uint8Array, b: Uint8Array): boolean => a.length === b.length && a.every((x, i) => x === b[i])

export class Carried {
  readonly making: Making
  readonly #from: CarriedFrom
  #path: string
  readonly #numbers = new Map<string, string>()
  readonly #parts = new Map<string, string>()
  readonly #notes = new Map<string, string>()
  constructor(from: CarriedFrom, making: Making, path: string) {
    this.#from = from
    this.making = making
    this.#path = path
  }

  readonly element = (e: Element): Element | undefined => {
    const [first] = this.nodes(e)
    return first === undefined || typeof first === 'string' ? undefined : first
  }
  readonly blocks = (all: readonly Element[]): readonly Element[] =>
    all.flatMap((e) => this.nodes(e)).filter((c) => typeof c !== 'string')
  readonly seat = (e: Element): BlockId => {
    const own = idOf(e),
      known = own === undefined ? undefined : this.#from.seatOf(own),
      id = known ?? this.making.block()
    if (own !== undefined) this.#from.seat(own, id)
    return id
  }
  readonly nodes = (e: Element): readonly Node[] => {
    const { words } = this.#from,
      value = e.attributes['w:val'],
      inside = (): readonly Node[] =>
        e.children.flatMap((c): readonly Node[] => (typeof c === 'string' ? [c] : this.nodes(c)))
    if (leftOut.has(e.name)) return []
    if (opened.has(e.name)) return inside()
    if (isOwnControl(e))
      return (
        child(e, 'w:sdtContent')?.children.flatMap((c): readonly Node[] =>
          typeof c === 'string' ? [c] : this.nodes(c),
        ) ?? []
      )
    if (e.name === 'w:pStyle' || e.name === 'w:rStyle' || e.name === 'w:tblStyle') {
      const to = words.styles.get(value ?? '')
      return to === undefined ? [] : [withAttributes(e, { 'w:val': to })]
    }
    if (e.name === 'w:numId') {
      const to = value === '0' ? '0' : words.lists.get(value ?? '')
      return to === undefined ? [] : [withAttributes(e, { 'w:val': to })]
    }
    if (e.name === 'w:bookmarkStart') {
      const named = nameByPerson(e)
      if (named === undefined || this.#from.named.has(named)) return []
    }
    if (e.name === 'w:bookmarkEnd' && !this.#numbers.has(`w:bookmark ${e.attributes['w:id'] ?? ''}`)) return []
    if (e.name === 'w:headerReference' || e.name === 'w:footerReference') return this.#edge(e)
    const attributes: Record<string, string | undefined> = {}
    for (const [name, v] of Object.entries(e.attributes)) {
      if (name === 'k' || name.startsWith('w:rsid') || name === 'w14:paraId' || name === 'w14:textId')
        attributes[name] = undefined
      else if (name.startsWith('r:') && v !== '') {
        const to = this.relation(v)
        if (to === undefined) return e.name === 'w:hyperlink' ? inside() : []
        attributes[name] = to
      }
    }
    if (e.name === 'w:bookmarkStart' || e.name === 'w:bookmarkEnd')
      attributes['w:id'] = this.number(`w:bookmark ${e.attributes['w:id'] ?? ''}`)
    if (e.name === 'wp:docPr' || e.name === 'pic:cNvPr') attributes['id'] = this.making.number()
    if (e.name === 'w:footnoteReference' || e.name === 'w:endnoteReference') {
      const to = this.note(e)
      if (to === undefined) return []
      return [element('w:footnoteReference', { 'w:id': to })]
    }
    if (e.attributes['w:author'] !== undefined && e.attributes['w:id'] !== undefined)
      attributes['w:id'] = this.making.number()
    if (trackedName.has(e.name))
      this.#from.say('A move that Word tracks was taken over as a deletion and an insertion by the same person')
    const name = trackedName.get(e.name) ?? e.name,
      kept =
        e.name === 'w:sdtPr'
          ? elementsOf(e)
              .filter((c) => c.name !== 'w:id' && c.name !== 'w:dataBinding' && c.name !== 'w15:dataBinding')
              .flatMap(this.nodes)
          : inside()
    const next = withChildren(withAttributes({ ...e, name }, attributes), kept),
      needs =
        idOf(e) !== undefined &&
        (isThrough(e.name) || e.name === 'w:p' || e.name === 'w:sectPr' || e.name === 'w:gridCol')
    return [needs ? withId(next, this.seat(e)) : next]
  }
  #edge(e: Element): readonly Node[] {
    const { came } = this.#from,
      relation = came.relation(came.main, e.attributes['r:id']),
      id =
        relation === undefined
          ? undefined
          : this.edge(e.name === 'w:headerReference' ? 'header' : 'footer', relation.target)
    return id === undefined ? [] : [withAttributes(e, { 'r:id': id })]
  }
  readonly edge = (kind: EdgeKind, theirs: string): string | undefined => {
    const { came, edgeOf, edgeMade } = this.#from,
      { making } = this,
      known = edgeOf(theirs, making),
      there = making.doc.part(making.doc.main)?.relations.find((r) => r.target === known)?.id,
      story = came.story(theirs)
    if (known !== undefined) return there ?? making.relationTo(kind, known)
    if (story === undefined) return undefined
    const inside = making.block(),
      path = making.part(kind, () =>
        withId(element(kind === 'header' ? 'w:hdr' : 'w:ftr', declared('w', 'r')), inside),
      ),
      [before, from] = [making.path, this.#path]
    edgeMade(theirs, path, making)
    making.enter(path)
    this.#path = theirs
    making.later(putting({ inside, after: null }, this.blocks(story.blocks)))
    making.enter(before)
    this.#path = from
    return making.relationTo(kind, path)
  }
  readonly number = (key: string): string => {
    const known = this.#numbers.get(key) ?? this.making.number()
    this.#numbers.set(key, known)
    return known
  }
  readonly relation = (id: string): string | undefined => {
    const { came, say } = this.#from,
      relation = came.relation(this.#path, id)
    if (relation === undefined) return undefined
    if (relation.external && relation.type === relationTypes.hyperlink && !opensOutside(relation)) {
      say('A link that opens something other than a web page or an email address was left out')
      return undefined
    }
    if (relation.external) return this.making.relate(relation.type, relation.target, true)
    const path = this.part(relation.target)
    return path === undefined ? undefined : this.making.relate(relation.type, path, false)
  }
  readonly part = (path: string): string | undefined => {
    const { came } = this.#from,
      { doc } = this.making,
      part = came.part(path),
      known = this.#parts.get(path)
    if (known !== undefined || part === undefined) return known
    const bytes =
        part.content.kind === 'bytes' ? part.content.bytes : bytesOfText(writeXml(withoutIds(part.content.tree))),
      dot = path.lastIndexOf('.')
    const there =
        part.relations.length > 0
          ? undefined
          : doc.paths.find((p) => {
              const own = doc.part(p)
              return own?.type === part.type && own.content.kind === 'bytes' && sameBytes(own.content.bytes, bytes)
            }),
      to = there ?? `${path.slice(0, dot)}${this.making.number()}${path.slice(dot)}`
    this.#parts.set(path, to)
    if (there !== undefined) return there
    const relations = part.relations.flatMap((r) => {
      const target = r.external ? r.target : this.part(r.target)
      return target === undefined ? [] : [{ id: r.id, type: r.type, target, external: r.external }]
    })
    this.making.before({
      kind: 'part',
      path: Schema.decodeUnknownSync(PartPath)(to),
      part: {
        type: readUserText(part.type),
        relations: this.#kept(relations),
        base64: Schema.decodeUnknownSync(KeptBytes)(base64(bytes)),
      },
    })
    return to
  }
  readonly note = (e: Element): string | undefined => {
    const { came, say } = this.#from,
      isFoot = e.name === 'w:footnoteReference',
      id = e.attributes['w:id'] ?? '',
      key = `${e.name} ${id}`,
      known = this.#notes.get(key),
      theirs = came.related(isFoot ? 'footnotes' : 'endnotes')
    const note = theirs === undefined ? undefined : came.story(theirs)?.blocks.find((n) => n.attributes['w:id'] === id)
    if (known !== undefined) return known
    if (note === undefined || theirs === undefined) return undefined
    if (!isFoot) say('A new endnote was taken over as a footnote')
    const number = this.making.number(),
      seat = this.#from.notesOf(this.making),
      [before, path] = [this.making.path, this.#path]
    this.#notes.set(key, number)
    this.making.enter(seat.path)
    this.#path = theirs
    const made = this.element(note)
    this.making.enter(before)
    this.#path = path
    if (made !== undefined)
      this.making.later(putting(seat, [withAttributes({ ...made, name: 'w:footnote' }, { 'w:id': number })]))
    return number
  }
  readonly wrapper = (e: Element): Element | undefined => {
    if (isOwnControl(e) || opened.has(e.name) || !wrappers.has(e.name)) return undefined
    const bare = this.element(
      withChildren(
        e,
        elementsOf(e).filter((c) => c.name === 'w:sdtPr' || c.name === 'w:sdtEndPr'),
      ),
    )
    return bare === undefined || !wrappers.has(bare.name) ? undefined : bare
  }
  #kept(
    all: readonly { readonly id: string; readonly type: string; readonly target: string; readonly external: boolean }[],
  ) {
    return all.map((r) => ({
      id: readSlotKey(r.id),
      type: readUserText(r.type),
      target: readUserText(r.target),
      external: r.external,
    }))
  }
}
