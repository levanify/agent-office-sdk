import { Schema } from 'effect'
import { Amount, isRefusal, refuse, UserText, type Context, type Refusal } from '@office/core'
import { LinkId, linkFrom, mayOpen, type LinkedNumber } from '@office/draw'
import { element, elementsOf, type Element } from '@office/ooxml'
import { writeSpot } from './address.ts'
import { base64 } from './base64.ts'
import { whyNotInContents } from './contents-kept.ts'
import type { DocReader } from './doc.ts'
import { hashOf, PartPath, sharedName, SlotKey, type BlockId } from './ids.ts'
import { linkedLevel, listDefinition, listUse, type ListKind } from './list-definitions.ts'
import { contentTypes, declared, relationTypes } from './parts.ts'
import type { NewPicture } from './picture-size.ts'
import { neededStyle } from './standard-styles.ts'
import { standardStyles } from './standard-styles.data.ts'
import { withNeighbours } from './neighbours.ts'
import { KeptBytes, keptXml, keyOf, type Step, type Steps } from './steps.ts'
import type { StyleKind } from './style-sheet.ts'
import { fresh, insteadOf, linkTag, newBlockId, type Invalid } from './targets.ts'
import { setting, valueOf } from './tree.ts'
import { runOf } from './text-changes.ts'

type SlotKind = 'styles' | 'numbering' | 'settings' | 'glossary'
type PartKind = SlotKind | 'footnotes' | 'endnotes' | 'header' | 'footer'
const relationName = (path: string, type: string, target: string): SlotKey =>
  Schema.decodeUnknownSync(SlotKey)(`r${sharedName(`${path} ${type} ${target}`)}`)
const mostCells = 60_000
const nobody = Schema.decodeUnknownSync(Amount)(0)
const plainName = (name: string): string => name.trim().toLowerCase().replaceAll(/\s+/g, ' ')
const rootOf = (kind: SlotKind): Element =>
  element(kind === 'glossary' ? 'w:glossaryDocument' : `w:${kind}`, declared('w'))

export class Making {
  readonly doc: DocReader
  readonly context: Context
  #path: string
  #cells = 0
  readonly #before: Step[] = []
  readonly #after: Step[] = []
  readonly #blocks = new Set<BlockId>()
  readonly #changed = new Map<BlockId, Element>()
  readonly #parts = new Map<string, string>()
  readonly #styles = new Map<string, string>()
  readonly #numbered = new Map<string, string>()
  readonly #slots = new Set<string>()
  readonly #relations = new Set<string>()
  constructor(doc: DocReader, context: Context, path: string = doc.main) {
    this.doc = doc
    this.context = context
    this.#path = path
  }
  get path(): string {
    return this.#path
  }
  readonly enter = (path: string): void => {
    this.#path = path
  }
  get theme() {
    return this.doc.formatting.sheet.theme
  }

  readonly steps = (main: readonly Step[], count?: number): Steps | Invalid => {
    const made = this.alsoInContents(main, count)
    return whyNotInContents(this.doc, made.steps) ?? made
  }
  readonly alsoInContents = (main: readonly Step[], count?: number): Steps => {
    const steps = withNeighbours(this.doc, [
      ...this.#before,
      ...insteadOf(this.doc, [...this.#changed.values()]),
      ...main,
      ...this.#after,
    ])
    return { steps, ...(count === undefined ? {} : { count: Schema.decodeUnknownSync(Amount)(count) }) }
  }
  readonly block = (): BlockId => {
    const id = newBlockId(this.doc, this.context, this.#blocks)
    this.#blocks.add(id)
    return id
  }
  readonly cells = (more: number): Invalid | undefined => {
    this.#cells += more
    return this.#cells <= mostCells
      ? undefined
      : refuse(
          'invalid',
          `That adds ${this.#cells} table cells, and one edit can add ${mostCells} at most. Make the table with its first rows, and add the others with insertTableRows`,
        )
  }
  readonly number = (): string => `x${fresh(this.context)}`
  readonly later = (step: Step): void => {
    this.#after.push(step)
  }
  readonly before = (step: Step): void => {
    this.#before.push(step)
  }
  readonly slot = (kind: SlotKind, e: Element, shared?: Amount): void => {
    const path = this.part(kind, () => rootOf(kind)),
      key = keyOf(e)
    if (this.#slots.has(`${path} ${key}`)) return
    this.#slots.add(`${path} ${key}`)
    this.#before.push({
      kind: 'slot',
      path: Schema.decodeUnknownSync(PartPath)(path),
      key,
      xml: keptXml(e),
      ...(shared === undefined ? {} : { shared }),
    })
  }
  readonly library = (): string => this.part('glossary', () => rootOf('glossary'))
  readonly needs = (kind: SlotKind, e: Element): void => {
    this.slot(kind, e, nobody)
  }
  readonly part = (kind: PartKind, make: () => Element): string => {
    const there = kind === 'header' || kind === 'footer' ? undefined : (this.#parts.get(kind) ?? this.doc.related(kind))
    if (there !== undefined) return there
    const path = this.#free(kind),
      type = Schema.decodeUnknownSync(UserText)(relationTypes[kind])
    this.#before.push({
      kind: 'part',
      path: Schema.decodeUnknownSync(PartPath)(path),
      part: { type: Schema.decodeUnknownSync(UserText)(contentTypes[kind]), relations: [], xml: keptXml(make()) },
      shared: nobody,
    })
    const id = relationName(this.doc.main, type, path)
    this.#before.push({
      kind: 'relation',
      path: this.doc.main,
      id,
      to: { id, type, target: Schema.decodeUnknownSync(UserText)(path), external: false },
      shared: nobody,
    })
    this.#parts.set(kind, path)
    return path
  }
  readonly relationTo = (kind: PartKind, path: string): string => relationName(this.doc.main, relationTypes[kind], path)
  readonly relate = (type: string, target: string, external: boolean, from: string = this.path): string => {
    const there = this.doc
        .part(from)
        ?.relations.find((r) => r.type === type && r.target === target && r.external === external)?.id,
      id = relationName(from, type, target),
      key = `${from} ${id}`
    if (there !== undefined && there !== id) return there
    if (this.#relations.has(key)) return id
    this.#relations.add(key)
    this.#before.push({
      kind: 'relation',
      path: Schema.decodeUnknownSync(PartPath)(from),
      id,
      to: {
        id,
        type: Schema.decodeUnknownSync(UserText)(type),
        target: Schema.decodeUnknownSync(UserText)(target),
        external,
      },
      shared: nobody,
    })
    return id
  }
  readonly picture = (picture: NewPicture): string => {
    const path = `${this.#folder()}media/p${fresh(this.context)}.${picture.ending}`
    for (const there of this.doc.paths) {
      const part = this.doc.part(there)
      if (part?.content.kind === 'bytes' && part.type === picture.type && same(part.content.bytes, picture.bytes))
        return this.relate(relationTypes.image, there, false)
    }
    this.#before.push({
      kind: 'part',
      path: Schema.decodeUnknownSync(PartPath)(path),
      part: {
        type: Schema.decodeUnknownSync(UserText)(picture.type),
        relations: [],
        base64: Schema.decodeUnknownSync(KeptBytes)(base64(picture.bytes)),
      },
    })
    return this.relate(relationTypes.image, path, false)
  }
  readonly standard = (id: string): string => {
    const known = this.#styles.get(id)
    if (known !== undefined) return known
    const needed = neededStyle(this.doc.formatting.sheet, id)
    if (needed?.made !== undefined) this.needs('styles', needed.made)
    this.#styles.set(id, needed?.id ?? id)
    return needed?.id ?? id
  }
  readonly named = (name: string, kind: StyleKind): string | Invalid => {
    const { sheet } = this.doc.formatting,
      there = sheet.named(name, kind),
      standard = standardStyles.find((s) => s.kind === kind && (plainName(s.name) === plainName(name) || s.id === name))
    if (there !== undefined) return there.id
    if (standard !== undefined) return this.standard(standard.id)
    return refuse(
      'invalid',
      `There is no style "${name}". There are: ${sheet.all
        .filter((s) => s.kind === kind && s.shown)
        .map((s) => s.name)
        .slice(0, 40)
        .join(', ')}`,
    )
  }
  readonly list = (kind: ListKind): string => {
    const bullets = typeof kind === 'string' || 'sign' in kind,
      look = hashOf(JSON.stringify(kind)).toString(36),
      { numbering } = this.doc.formatting,
      known = bullets ? undefined : this.#numbered.get(look)
    if (known !== undefined) return known
    const definition = bullets ? `d${look}` : `d${fresh(this.context)}`,
      use = `u${definition}`
    if (bullets && numbering.has(use)) return use
    if (!bullets) this.#numbered.set(look, use)
    if (!this.#hasDefinition(definition)) this.needs('numbering', listDefinition(kind, definition, this.theme))
    this.needs(
      'numbering',
      listUse(
        use,
        definition,
        bullets ? new Map() : new Map([[0, typeof kind === 'object' && 'numbers' in kind ? (kind.from ?? 1) : 1]]),
      ),
    )
    return use
  }
  readonly endLists = (): void => {
    this.#numbered.clear()
  }
  readonly styleList = (kind: ListKind, level: number, style: string): string => {
    const definition = `h${hashOf(JSON.stringify(kind)).toString(36)}`,
      use = `u${definition}`,
      path = this.doc.related('numbering'),
      tree = path === undefined ? undefined : this.doc.tree(path)
    const now =
      (tree === undefined ? [] : elementsOf(tree)).find((e) => e.attributes['w:abstractNumId'] === definition) ??
      listDefinition(kind, definition, this.theme)
    this.slot('numbering', linkedLevel(now, level, style))
    if (!this.doc.formatting.numbering.has(use)) this.needs('numbering', listUse(use, definition))
    return use
  }
  readonly restarted = (list: string, level: number, from: number): string => {
    const path = this.doc.related('numbering'),
      tree = path === undefined ? undefined : this.doc.tree(path),
      num = (tree === undefined ? [] : elementsOf(tree)).find(
        (e) => e.name === 'w:num' && e.attributes['w:numId'] === list,
      ),
      use = `u${fresh(this.context)}`
    this.slot('numbering', listUse(use, valueOf(num, 'w:abstractNumId') ?? '0', new Map([[level, from]])))
    return use
  }
  readonly hyperlink = (to: string, runs: readonly Element[]): Element | Invalid => {
    if (mayOpen(to))
      return element('w:hyperlink', { 'r:id': this.relate(relationTypes.hyperlink, to, true), 'w:history': '1' }, runs)
    return refuse(
      'invalid',
      'A link leads to a web page (https://), an email address (mailto:), a telephone number (tel:) or a place in this document. Others could run something',
    )
  }
  readonly linked = (
    { artifact, address, format, oldIsFine }: LinkedNumber,
    look: Element | undefined,
    block: BlockId,
  ): Element | Refusal<'invalid'> => {
    const id = Schema.decodeUnknownSync(LinkId)(`l_${fresh(this.context)}`),
      link = linkFrom(this.context, { id, at: writeSpot({ block, inside: id }), artifact, address, format, oldIsFine })
    if (isRefusal(link)) return refuse('invalid', link.message, undefined, link.old)
    this.#after.push({ kind: 'link', id, link })
    return linkControl(id, this.number(), link.shown, look)
  }
  readonly now = (id: BlockId): Element | undefined => this.#changed.get(id) ?? this.doc.find(id)
  readonly change = (id: BlockId, change: (e: Element) => Element): void => {
    const now = this.now(id)
    if (now !== undefined) this.#changed.set(id, change(now))
  }
  #folder(): string {
    return this.doc.main.slice(0, this.doc.main.lastIndexOf('/') + 1)
  }
  #free(kind: PartKind): string {
    const taken = new Set([...this.doc.paths, ...this.#parts.values()]),
      numbered = kind === 'header' || kind === 'footer' ? kind + fresh(this.context) : kind
    let path = `${this.#folder()}${numbered}.xml`
    for (let n = 2; taken.has(path); n++) path = `${this.#folder()}${numbered}${n}.xml`
    return path
  }
  #hasDefinition(id: string): boolean {
    const path = this.doc.related('numbering'),
      tree = path === undefined ? undefined : this.doc.tree(path)
    return tree !== undefined && elementsOf(tree).some((e) => e.attributes['w:abstractNumId'] === id)
  }
}
export const linkControl = (id: string, number: string, shown: string, look: Element | undefined): Element =>
  element('w:sdt', {}, [
    element('w:sdtPr', {}, [
      setting('w:alias', 'Linked number'),
      setting('w:tag', linkTag(id)),
      setting('w:id', number),
    ]),
    element('w:sdtContent', {}, [runOf(shown, look)]),
  ])
const same = (a: Uint8Array, b: Uint8Array): boolean => a.length === b.length && a.every((x, i) => x === b[i])
