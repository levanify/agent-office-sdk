import { Schema } from 'effect'
import { UserText, type KeptXml, type Place } from '@office/core'
import {
  applyChartStep,
  Margin,
  type ChartStep,
  type Link,
  type LinkId,
  type Media,
  type Source,
  type SourceId,
  type WordsThere,
  type WritesMargin,
} from '@office/draw'
import { canonicalXml, elementsOf, readIfWhole, textOfBytes, type Element, type Relation } from '@office/ooxml'
import { addressOf, anchorFor, readFootnotes } from './address.ts'
import { whyNoComment } from './blocks-fit.ts'
import { anchorNow, wordsAt } from './words-there.ts'
import { checkSeat, putBlocks, seatOf, takeBlocks } from './block-seats.ts'
import { chartsWritten } from './charts.ts'
import { anchorsAfter, anchorsCarried, carriedBack, setAnchor, type Anchor } from './carried-anchors.ts'
import { blocksOf, sectionsOf, type Block, type Section } from './flow.ts'
import { Formatting } from './formatting.ts'
import { PartPath, SlotKey, type BlockId } from './ids.ts'
import { InsideBlocks } from './inside-blocks.ts'
import { countedLists, type CountedLists } from './list-labels.ts'
import type { ListLabel } from './numbering.ts'
import { contentsAfter, contentsIn, type ContentsField, type ContentsThere } from './contents-lines.ts'
import { must } from './must-be-there.ts'
import { sharing, stays, storedPart, storedRelation, withRelation, withSlot } from './part-steps.ts'
import { RelationIndex, relationTypes, treeIn, type Part } from './parts.ts'
import { neighboursAt } from './neighbours.ts'
import { placeOfBlock } from './places.ts'
import { keptBlocks, keptXml, keyOf, markOfTree, readKept, type CarryStep, type Step } from './steps.ts'
import { SettledFields } from './settled-fields.ts'
import { ShownMemory } from './shown-memory.ts'
import { Story } from './story.ts'
import { idOf, sameTree } from './tree.ts'
import type { DocReader } from './doc-reader.ts'
import { Users } from './users.ts'

export type { DocReader, Holds } from './doc-reader.ts'
export interface DocStart {
  readonly title: string
  readonly savedTitle: string
  readonly main: PartPath
  readonly parts: ReadonlyMap<string, Part>
  readonly originals: ReadonlyMap<string, Uint8Array>
  readonly margin: Margin
  readonly memory?: ShownMemory
}

const storyNames: ReadonlySet<string> = new Set(['w:document', 'w:hdr', 'w:ftr', 'w:footnotes', 'w:endnotes'])
const lasting = <T>(version: number, value: T) => ({ version, value })

export class Doc implements DocReader, WritesMargin {
  readonly kind = 'document'
  readonly margin: Margin
  readonly main: PartPath
  readonly savedTitle: string
  #title: string
  #version = 0
  readonly memory: ShownMemory
  readonly #parts: Map<string, Part>
  readonly #originals: ReadonlyMap<string, Uint8Array>
  readonly #stories = new Map<string, Story>()
  readonly #charts = new WeakMap<Part, Element>()
  readonly #relations = new RelationIndex()
  readonly #users = new Users()
  #recording: Step[] | undefined
  readonly #kept = new Map<string, Element>()
  #formatting:
    | { readonly version: number; readonly from: readonly (Element | undefined)[]; readonly value: Formatting }
    | undefined
  #resources = 0
  readonly #inside = new InsideBlocks()
  readonly #settled = new SettledFields(this, () => {
    this.#version++
  })
  #blocks: { readonly version: number; readonly value: readonly Block[] } | undefined
  #paragraphs: { readonly version: number; readonly value: readonly Element[] } | undefined
  #contentsThere: { readonly version: number; readonly value: ContentsThere } | undefined
  #listed: CountedLists | undefined
  #sections: { readonly version: number; readonly value: readonly Section[] } | undefined
  #footnotes: { readonly version: number; readonly value: readonly BlockId[] } | undefined
  #order: { readonly version: number; readonly value: ReadonlyMap<BlockId, number> } | undefined
  constructor(start: DocStart) {
    this.#title = start.title
    this.savedTitle = start.savedTitle
    this.main = start.main
    this.margin = start.margin
    this.memory = start.memory ?? new ShownMemory()
    this.#parts = new Map(start.parts)
    this.#originals = start.originals
    for (const [path, part] of start.parts) this.#tell(path, part)
    if (!this.#stories.has(start.main)) throw new Error('This file has no document in it')
  }
  get title(): string {
    return this.#title
  }
  get version(): number {
    return this.#version
  }
  get paths(): readonly string[] {
    return [...this.#parts.keys()]
  }
  get stories(): readonly Story[] {
    return [...this.#stories.values()].sort((a, b) =>
      a.path === b.path ? 0 : a.path === this.main || (b.path !== this.main && a.path < b.path) ? -1 : 1,
    )
  }
  get body(): Story {
    return must(this.#stories.get(this.main))
  }
  get formatting(): Formatting {
    if (this.#formatting?.version === this.#version) return this.#formatting.value
    const from = [this.#relatedTree('styles'), this.#relatedTree('numbering'), this.#relatedTree('theme')]
    if (this.#formatting === undefined || from.some((e, i) => e !== this.#formatting?.from[i]))
      this.#formatting = { version: this.#version, from, value: new Formatting(from[0], from[1], from[2]) }
    else this.#formatting = { ...this.#formatting, version: this.#version }
    return this.#formatting.value
  }
  get blocks(): readonly Block[] {
    if (this.#blocks?.version !== this.#version)
      this.#blocks = lasting(this.#version, blocksOf(this.body.blocks, this.#blocks?.value))
    return this.#blocks.value
  }
  get paragraphs(): readonly Element[] {
    if (this.#paragraphs?.version !== this.#version)
      this.#paragraphs = lasting(
        this.#version,
        this.blocks.flatMap((b) => this.paragraphsOf(b.element)),
      )
    return this.#paragraphs.value
  }
  get contentsFields(): readonly ContentsField[] {
    if (this.#contentsThere?.version !== this.#version)
      this.#contentsThere = lasting(
        this.#version,
        this.#contentsThere === undefined ? contentsIn(this) : contentsAfter(this, this.#contentsThere.value),
      )
    return this.#contentsThere.value.fields
  }
  get resources(): number {
    return this.#resources
  }
  get labels(): ReadonlyMap<BlockId, ListLabel> {
    if (this.#listed?.version !== this.#version) this.#listed = countedLists(this, this.#listed)
    return this.#listed.labels
  }
  get sections(): readonly Section[] {
    if (this.#sections?.version !== this.#version)
      this.#sections = lasting(this.#version, sectionsOf(this.body.container, this.blocks))
    return this.#sections.value
  }
  get footnotes(): readonly BlockId[] {
    if (this.#footnotes?.version !== this.#version) this.#footnotes = lasting(this.#version, readFootnotes(this))
    return this.#footnotes.value
  }
  readonly story = (path: string): Story | undefined => this.#stories.get(path)
  readonly storyOf = (id: BlockId): Story | undefined => {
    for (const s of this.#stories.values()) if (s.has(id)) return s
    return undefined
  }
  readonly find = (id: BlockId): Element | undefined => this.storyOf(id)?.find(id)
  readonly placeOf = (id: BlockId): Place => placeOfBlock(this, id)
  readonly blockAt = (id: BlockId): number | undefined => {
    if (this.#order?.version !== this.#version)
      this.#order = lasting(this.#version, new Map(this.blocks.map((b, i) => [b.id, i])))
    return this.#order.value.get(id)
  }
  readonly inline = this.#inside.inline
  readonly holds = this.#inside.holds
  readonly paragraphsOf = this.#inside.paragraphsOf
  readonly treeOf = (step: { readonly xml: KeptXml }): Element => {
    const known = this.#kept.get(step.xml) ?? readKept(step.xml)
    if (this.#kept.size > 20_000) this.#kept.clear()
    this.#kept.set(step.xml, known)
    return known
  }
  readonly label = (id: BlockId): ListLabel | undefined => this.labels.get(id)
  readonly part = (path: string): Part | undefined => this.#parts.get(path)
  readonly tree = (path: string): Element | undefined => this.#stories.get(path)?.tree ?? treeIn(this.#parts.get(path))
  readonly related = (kind: keyof typeof relationTypes): string | undefined =>
    this.#parts.get(this.main)?.relations.find((r) => !r.external && r.type === relationTypes[kind])?.target
  readonly relation = (path: string, id: string | undefined): Relation | undefined =>
    this.#relations.find(this.#parts.get(path), id)
  readonly original = (path: string): Uint8Array | undefined => this.#originals.get(path)
  readonly media = (path: string): Media | undefined => {
    const part = this.#parts.get(path)
    return part?.content.kind === 'bytes' ? { bytes: part.content.bytes, type: part.type } : undefined
  }
  readonly chart = (path: string): Element | undefined => {
    const part = this.#parts.get(path),
      known = part === undefined ? undefined : this.#charts.get(part)
    if (part?.content.kind !== 'bytes' || known !== undefined || !/\.chart(ex)?\+xml$/.test(part.type)) return known
    const made = readIfWhole(canonicalXml(textOfBytes(part.content.bytes)))
    if (made !== undefined) this.#charts.set(part, made)
    return made
  }
  readonly anchorFor = (address: string): UserText | undefined => anchorFor(this, address)
  readonly addressOf = (anchor: UserText): string | undefined => addressOf(this, anchor)
  readonly wordsAt = (anchor: UserText): WordsThere | undefined => wordsAt(this, anchor)
  readonly anchorNow = (anchor: UserText, words: WordsThere | undefined): UserText | undefined =>
    anchorNow(this, anchor, words)
  readonly whyNoComment = (anchor: UserText): string | undefined => whyNoComment(this, anchor)

  readonly rename = (title: string): void => {
    const before = this.#title
    this.#title = title
    this.#did({ kind: 'title', title: Schema.decodeUnknownSync(UserText)(before) })
  }
  readonly record = (
    change: () => void,
    failed: (back: readonly Step[]) => void = () => undefined,
  ): readonly Step[] => {
    const outer = this.#recording,
      mine: Step[] = []
    this.#settled.begin()
    this.#recording = mine
    try {
      change()
    } catch (error) {
      this.#recording = undefined
      failed([...mine])
      throw error
    } finally {
      this.#recording = outer
      this.#kept.clear()
    }
    return mine
  }
  readonly settle = this.#settled.settle
  readonly putSettled = this.#settled.putSettled
  readonly change = (id: BlockId, change: (e: Element) => Element): void => {
    const story = must(this.storyOf(id)),
      before = story.find(id)
    let after: Element | undefined
    story.change(id, (e) => [(after = change(e))])
    if (before === undefined || after === undefined || sameTree(before, after)) return
    this.#settled.stoodAt(before)
    this.#did({ kind: 'instead', of: idOf(after) ?? id, was: markOfTree(after), xml: keptXml(before) })
  }
  readonly take = (ids: readonly BlockId[]): void => {
    for (const id of ids) {
      const story = must(this.storyOf(id)),
        parent = story.pathTo(id).at(-2) ?? story.container,
        inside = idOf(parent) ?? story.id,
        all = elementsOf(parent),
        at = all.findIndex((e) => idOf(e) === id),
        before = all[at]
      const after = all.slice(0, Math.max(0, at)).findLast((e) => idOf(e) !== undefined)
      if (before === undefined) throw new Error('That block is not in this document')
      story.change(id, () => [])
      this.#did({
        kind: 'put',
        inside,
        after: after === undefined ? null : (idOf(after) ?? null),
        near: neighboursAt(all, at, at + 1),
        xml: keptBlocks([before]),
      })
    }
  }
  readonly put = (inside: BlockId, after: BlockId | null, blocks: readonly Element[]): void => {
    if (blocks.length === 0) return
    checkSeat(this, inside, after)
    putBlocks(this, inside, after, blocks)
    this.#did({
      kind: 'take',
      ids: blocks.flatMap((b) => {
        const id = idOf(b)
        return id === undefined ? [] : [id]
      }),
    })
  }
  readonly move = (ids: readonly BlockId[], inside: BlockId, after: BlockId | null): void => {
    let left = ids,
      behind = after
    checkSeat(this, inside, after)
    while (left.length > 0) {
      const { run, seat, near } = seatOf(this, left),
        last = run.at(-1) ?? null
      left = left.slice(run.length)
      if (seat.inside !== inside || seat.after !== behind) {
        putBlocks(this, inside, behind, takeBlocks(this, seat.inside, run))
        this.#did({ kind: 'move', ids: run, ...seat, near })
      }
      behind = last
    }
  }
  readonly putPart = (path: string, next: Part | undefined, shared?: number): void => {
    const before = this.#parts.get(path),
      tree = this.tree(path),
      users = this.#users.ofPart(this, path)
    if (stays(before, next, users, shared)) return
    this.#resources++
    if (next === undefined) this.#parts.delete(path)
    else this.#parts.set(path, next)
    this.#stories.delete(path)
    if (next !== undefined) this.#tell(path, next)
    this.#did({
      kind: 'part',
      path: Schema.decodeUnknownSync(PartPath)(path),
      ...sharing(before, next, users),
      part: before === undefined ? null : storedPart(before, tree),
    })
  }
  readonly relate = (path: string, id: string, to: Omit<Relation, 'id'> | undefined, shared?: number): void => {
    const part = must(this.#parts.get(path)),
      before = part.relations.find((r) => r.id === id),
      next = to === undefined ? undefined : { id, type: to.type, target: to.target, external: to.external }
    if (stays(before, next, shared === undefined ? 0 : this.#users.ofRelation(this, path, id), shared)) return
    this.#parts.set(path, { ...part, relations: withRelation(part.relations, before, next) })
    this.#resources++
    this.#did({
      kind: 'relation',
      path: Schema.decodeUnknownSync(PartPath)(path),
      id: Schema.decodeUnknownSync(SlotKey)(id),
      to: before === undefined ? null : storedRelation(before),
      ...sharing(before, next, before === undefined ? this.#users.ofRelation(this, path, id) : 0),
    })
  }
  readonly putSlot = (path: string, key: string, next: Element | undefined, shared?: number): void => {
    const part = must(this.#parts.get(path)),
      tree = must(treeIn(part)),
      before = elementsOf(tree).find((e) => keyOf(e) === key),
      users = before === undefined || next === undefined ? this.#users.ofSlot(this, key) : 0
    if (stays(before, next, users, shared)) return
    this.#parts.set(path, { ...part, content: { kind: 'tree', tree: withSlot(tree, before, next) } })
    this.#did({
      kind: 'slot',
      path: Schema.decodeUnknownSync(PartPath)(path),
      key: Schema.decodeUnknownSync(SlotKey)(key),
      xml: before === undefined ? null : keptXml(before),
      ...sharing(before, next, users),
    })
  }
  readonly putLink = (id: LinkId, next: Link | undefined): void => {
    this.#did({ kind: 'link', id, link: this.margin.putLink(id, next) ?? null })
  }

  readonly putAnchor = (anchor: Anchor): void => {
    const before = setAnchor(this.margin, anchor)
    if (before !== undefined) this.#did({ kind: 'anchor', ...before })
  }
  readonly carry = (step: CarryStep): void => {
    const moved = anchorsCarried(this, step)
    this.#did(carriedBack(step))
    moved.forEach(this.putAnchor)
  }
  readonly rewrite = (id: BlockId, next: Element): void => {
    const before = this.find(id)
    const { moved, lost } = before === undefined ? { moved: [], lost: [] } : anchorsAfter(this, before, next)
    moved.forEach(this.putAnchor)
    for (const id of lost) this.putSource(id, undefined)
    this.change(id, () => next)
  }
  readonly putSource = (id: SourceId, next: Source | undefined): void => {
    this.#did({ kind: 'source', id, source: this.margin.putSource(id, next) ?? null })
  }

  readonly followChart = (step: ChartStep): void => {
    const back: ChartStep[] = []
    this.record(() => {
      back.push(applyChartStep(chartsWritten(this), step))
    })
    for (const undo of back) this.#did({ kind: 'chart', step: undo })
  }

  #did(step: Step): void {
    this.#version++
    this.#recording?.unshift(step)
  }
  #tell(path: string, part: Part): void {
    if (part.content.kind === 'tree' && storyNames.has(part.content.tree.name))
      this.#stories.set(path, new Story(Schema.decodeUnknownSync(PartPath)(path), part.content.tree))
  }
  #relatedTree(kind: keyof typeof relationTypes): Element | undefined {
    const path = this.related(kind)
    return path === undefined ? undefined : treeIn(this.#parts.get(path))
  }
}
