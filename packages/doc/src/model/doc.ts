import { Amount, UserText, type KeptXml, type Place } from '@office/core'
import { applyChartStep, Margin, type ChartStep, type HasMargin, type Link, type LinkId, type Media, type Source, type SourceId, type WordsThere, type WritesMargin } from '@office/draw'
import { canonicalXml, elementsOf, everyElement, readXml, textOf, textOfBytes, withChildren, type Element, type Relation } from '@office/ooxml'
import { addressOf, anchorFor, readFootnotes } from './address.ts'
import { base64 } from './base64.ts'
import { whyNoComment } from './blocks-fit.ts'
import { anchorNow, wordsAt } from './words-there.ts'
import { chartsWritten } from './charts.ts'
import { anchorsAfter, anchorsCarried, carriedBack, setAnchor, type Anchor } from './carried-anchors.ts'
import { blocksOf, cellsOf, paragraphsIn, rowsOf, sectionsOf, type Block, type Section } from './flow.ts'
import { Formatting } from './formatting.ts'
import { PartPath, SlotKey, type BlockId } from './ids.ts'
import { readInline, type Inline } from './inline.ts'
import { countedLists, type CountedLists } from './list-labels.ts'
import type { ListLabel } from './numbering.ts'
import { contentsAfter, contentsIn, type ContentsField, type ContentsThere } from './contents-lines.ts'
import { contentsNow, settledContents, type Contents } from './contents-now.ts'
import { referenceNumbers, settledNumbers, type Numbers, type SettledBlocks, type SettledNumbers, type SettledStretch } from './reference-numbers.ts'
import { RelationIndex, relationTypes, treeIn, type Part } from './parts.ts'
import { neighboursAt } from './neighbours.ts'
import { holderOf, placeOfBlock } from './places.ts'
import { KeptBytes, keptBlocks, keptXml, keyOf, markOfTree, readBlocks, readKept, type CarryStep, type Neighbours, type Step } from './steps.ts'
import { ShownMemory } from './shown-memory.ts'
import { Story, type StoryReader } from './story.ts'
import { add, idOf, sameTree } from './tree.ts'
import { Users } from './users.ts'

export interface DocReader extends HasMargin {
  readonly kind: 'document'
  readonly title: string
  readonly savedTitle: string
  readonly main: PartPath
  readonly version: number
  readonly blocks: readonly Block[]
  readonly paragraphs: readonly Element[]
  readonly contentsFields: readonly ContentsField[]
  readonly sections: readonly Section[]
  readonly footnotes: readonly BlockId[]
  readonly formatting: Formatting
  readonly memory: ShownMemory
  readonly paths: readonly string[]
  readonly body: StoryReader
  readonly stories: readonly StoryReader[]
  readonly story: (path: string) => StoryReader | undefined
  readonly storyOf: (id: BlockId) => StoryReader | undefined
  readonly find: (id: BlockId) => Element | undefined
  readonly placeOf: (id: BlockId) => Place
  readonly blockAt: (id: BlockId) => number | undefined
  readonly inline: (paragraph: Element) => Inline
  readonly holds: (block: Element) => Holds
  readonly paragraphsOf: (block: Element) => readonly Element[]
  readonly label: (id: BlockId) => ListLabel | undefined
  readonly labels: ReadonlyMap<BlockId, ListLabel>
  readonly resources: number
  readonly treeOf: (step: Readonly<Kept>) => Element
  readonly part: (path: string) => Part | undefined
  readonly tree: (path: string) => Element | undefined
  readonly related: (kind: keyof typeof relationTypes) => string | undefined
  readonly relation: (path: string, id: string | undefined) => Relation | undefined
  readonly original: (path: string) => Uint8Array | undefined
  readonly media: (path: string) => Media | undefined
  readonly chart: (path: string) => Element | undefined
}
export interface Holds { readonly fields: boolean; readonly bookmarks: boolean; readonly notes: boolean; readonly objects: boolean; readonly contents: boolean }
interface Calculated { readonly numbers: Numbers; readonly contents: Contents }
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
const nothing: Readonly<Holds> = { fields: false, bookmarks: false, notes: false, objects: false, contents: false }
const objects: ReadonlySet<string> = new Set(['w:drawing', 'w:pict', 'w:object'])
interface Kept { readonly xml: KeptXml }
interface Seat { readonly inside: BlockId; readonly after: BlockId | null }
const mostRounds = 4
function together(all: readonly SettledBlocks[]): SettledBlocks {
  const anchors = all.flatMap((s) => s.anchors ?? []), stretches = all.flatMap((s) => s.stretches ?? []), first = all.find((s) => s.first !== undefined)?.first
  return { blocks: all.flatMap((s) => s.blocks), ...(anchors.length === 0 ? {} : { anchors }), ...(stretches.length === 0 ? {} : { stretches }), ...(first === undefined ? {} : { first }) }
}
const lasting = <T,>(version: number, value: T) => ({ version, value })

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
  readonly #inline = new WeakMap<Element, Inline>()
  readonly #holds = new WeakMap<Element, Holds>()
  readonly #charts = new WeakMap<Part, Element>()
  readonly #relations = new RelationIndex()
  readonly #users = new Users()
  #recording: Step[] | undefined
  readonly #kept = new Map<string, Element>()
  #calculated: Calculated | undefined
  readonly #stood = new Map<BlockId, Element>()
  #formatting: { readonly version: number; readonly from: readonly (Element | undefined)[]; readonly value: Formatting } | undefined
  readonly #inside = new WeakMap<Element, readonly Element[]>()
  #resources = 0
  #blocks: { readonly version: number; readonly value: readonly Block[] } | undefined
  #paragraphs: { readonly version: number; readonly value: readonly Element[] } | undefined
  #contentsThere: { readonly version: number; readonly value: ContentsThere } | undefined
  #counted: { readonly version: number; readonly value: Numbers } | undefined
  #contentsThen: { readonly version: number; readonly value: Contents } | undefined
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
  get title(): string { return this.#title }
  get version(): number { return this.#version }
  get paths(): readonly string[] { return [...this.#parts.keys()] }
  get stories(): readonly Story[] { return [...this.#stories.values()].sort((a, b) => (a.path === b.path ? 0 : a.path === this.main || (b.path !== this.main && a.path < b.path) ? -1 : 1)) }
  get body(): Story { return this.#must(this.#stories.get(this.main)) }
  get formatting(): Formatting {
    if (this.#formatting?.version === this.#version) return this.#formatting.value
    const from = [this.#relatedTree('styles'), this.#relatedTree('numbering'), this.#relatedTree('theme')]
    if (this.#formatting === undefined || from.some((e, i) => e !== this.#formatting?.from[i])) this.#formatting = { version: this.#version, from, value: new Formatting(from[0], from[1], from[2]) }
    else this.#formatting = { ...this.#formatting, version: this.#version }
    return this.#formatting.value
  }
  get blocks(): readonly Block[] {
    if (this.#blocks?.version !== this.#version) this.#blocks = lasting(this.#version, blocksOf(this.body.blocks, this.#blocks?.value))
    return this.#blocks.value
  }
  get paragraphs(): readonly Element[] {
    if (this.#paragraphs?.version !== this.#version) this.#paragraphs = lasting(this.#version, this.blocks.flatMap((b) => this.paragraphsOf(b.element)))
    return this.#paragraphs.value
  }
  get contentsFields(): readonly ContentsField[] {
    if (this.#contentsThere?.version !== this.#version) this.#contentsThere = lasting(this.#version, this.#contentsThere === undefined ? contentsIn(this) : contentsAfter(this, this.#contentsThere.value))
    return this.#contentsThere.value.fields
  }
  get resources(): number { return this.#resources }
  get labels(): ReadonlyMap<BlockId, ListLabel> {
    if (this.#listed?.version !== this.#version) this.#listed = countedLists(this, this.#listed)
    return this.#listed.labels
  }
  get sections(): readonly Section[] {
    if (this.#sections?.version !== this.#version) this.#sections = lasting(this.#version, sectionsOf(this.body.container, this.blocks))
    return this.#sections.value
  }
  get footnotes(): readonly BlockId[] {
    if (this.#footnotes?.version !== this.#version) this.#footnotes = lasting(this.#version, readFootnotes(this))
    return this.#footnotes.value
  }
  readonly story = (path: string): Story | undefined => this.#stories.get(path)
  readonly storyOf = (id: BlockId): Story | undefined => { for (const s of this.#stories.values()) if (s.has(id)) return s; return undefined }
  readonly find = (id: BlockId): Element | undefined => this.storyOf(id)?.find(id)
  readonly placeOf = (id: BlockId): Place => placeOfBlock(this, id)
  readonly blockAt = (id: BlockId): number | undefined => {
    if (this.#order?.version !== this.#version) this.#order = lasting(this.#version, new Map(this.blocks.map((b, i) => [b.id, i])))
    return this.#order.value.get(id)
  }
  readonly inline = (paragraph: Element): Inline => {
    const known = this.#inline.get(paragraph)
    if (known !== undefined) return known
    const made = readInline(paragraph)
    this.#inline.set(paragraph, made)
    return made
  }
  readonly holds = (block: Element): Holds => {
    const known = this.#holds.get(block)
    if (known !== undefined) return known
    let { fields, bookmarks, notes, objects: drawn, contents } = nothing
    if (block.name === 'w:tbl') for (const part of elementsOf(block)) { const own = this.holds(part); fields ||= own.fields; bookmarks ||= own.bookmarks; notes ||= own.notes; drawn ||= own.objects; contents ||= own.contents }
    else for (const e of everyElement(block)) if (e.name === 'w:fldChar' || e.name === 'w:fldSimple') fields = true; else if (e.name === 'w:bookmarkStart') bookmarks = true; else if (e.name.endsWith('noteReference')) notes = true; else if (objects.has(e.name)) drawn = true; else if (e.name === 'w:instrText' && /\bTOC\b/i.test(textOf(e))) contents = true
    const made = fields || bookmarks || notes || drawn ? { fields, bookmarks, notes, objects: drawn, contents } : nothing
    this.#holds.set(block, made)
    return made
  }
  readonly treeOf = (step: Readonly<Kept>): Element => {
    const known = this.#kept.get(step.xml) ?? readKept(step.xml)
    if (this.#kept.size > 20_000) this.#kept.clear()
    this.#kept.set(step.xml, known)
    return known
  }
  readonly paragraphsOf = (block: Element): readonly Element[] => {
    const known = this.#inside.get(block)
    if (known !== undefined) return known
    const made = block.name === 'w:p' ? [block] : block.name === 'w:tbl' ? rowsOf(block).flatMap(this.paragraphsOf) : block.name === 'w:tr' ? cellsOf(block).flatMap((c) => [...paragraphsIn(elementsOf(c))]) : [...paragraphsIn([block])]
    this.#inside.set(block, made)
    return made
  }
  readonly label = (id: BlockId): ListLabel | undefined => this.labels.get(id)
  readonly part = (path: string): Part | undefined => this.#parts.get(path)
  readonly tree = (path: string): Element | undefined => this.#stories.get(path)?.tree ?? treeIn(this.#parts.get(path))
  readonly related = (kind: keyof typeof relationTypes): string | undefined => this.#parts.get(this.main)?.relations.find((r) => !r.external && r.type === relationTypes[kind])?.target
  readonly relation = (path: string, id: string | undefined): Relation | undefined => this.#relations.find(this.#parts.get(path), id)
  readonly original = (path: string): Uint8Array | undefined => this.#originals.get(path)
  readonly media = (path: string): Media | undefined => { const part = this.#parts.get(path); return part?.content.kind === 'bytes' ? { bytes: part.content.bytes, type: part.type } : undefined }
  readonly chart = (path: string): Element | undefined => {
    const part = this.#parts.get(path), known = part === undefined ? undefined : this.#charts.get(part)
    if (part?.content.kind !== 'bytes' || known !== undefined || !part.type.endsWith('.chart+xml')) return known
    const made = readXml(canonicalXml(textOfBytes(part.content.bytes)))
    this.#charts.set(part, made)
    return made
  }
  readonly anchorFor = (address: string): UserText | undefined => anchorFor(this, address)
  readonly addressOf = (anchor: UserText): string | undefined => addressOf(this, anchor)
  readonly wordsAt = (anchor: UserText): WordsThere | undefined => wordsAt(this, anchor)
  readonly anchorNow = (anchor: UserText, words: WordsThere | undefined): UserText | undefined => anchorNow(this, anchor, words)
  readonly whyNoComment = (anchor: UserText): string | undefined => whyNoComment(this, anchor)

  readonly rename = (title: string): void => { const before = this.#title; this.#title = title; this.#did({ kind: 'title', title: UserText.parse(before) }) }
  readonly record = (change: () => void, failed: (back: readonly Step[]) => void = () => undefined): readonly Step[] => {
    const outer = this.#recording, mine: Step[] = []
    this.#calculated ??= { numbers: this.#count(), contents: this.#contents() }
    this.#recording = mine
    try { change() } catch (error) { this.#recording = undefined; failed([...mine]); throw error } finally { this.#recording = outer; this.#kept.clear() }
    return mine
  }
  readonly settle = (): SettledNumbers | undefined => {
    let was = this.#calculated
    const before: SettledBlocks[] = [], after: SettledBlocks[] = [], put = (settled: { readonly before: SettledBlocks; readonly after: SettledBlocks } | undefined): void => {
      if (settled === undefined) return
      const anchors = this.putSettled(settled.after)
      after.push(settled.after)
      before.unshift(anchors.length === 0 ? settled.before : { ...settled.before, anchors })
    }
    for (let round = 0; was !== undefined && round < mostRounds; round++) {
      const done = after.length, numbers = this.#count()
      put(settledNumbers(this, was.numbers, numbers, this.#stood))
      const contents = this.#contents()
      put(settledContents(this, was.contents, contents))
      was = after.length === done ? undefined : { numbers, contents }
    }
    this.#calculated = undefined
    this.#stood.clear()
    if (after.length === 0) return undefined
    return { before: together(before), after: together(after), count: after.reduce((sum, { blocks, stretches = [] }) => sum + blocks.length + stretches.length, 0) }
  }
  readonly putSettled = ({ blocks, anchors = [], stretches = [], first }: SettledBlocks): Anchor[] => {
    const before: Anchor[] = [], put = (anchor: Anchor): void => { const had = setAnchor(this.margin, anchor); if (had !== undefined) before.push(had) }
    const follow = (stretch: SettledStretch): void => { this.#stretch(stretch, put) }
    if (first === 'stretches') stretches.forEach(follow)
    for (const { block, xml } of blocks) {
      const next = readKept(xml), now = this.find(block)
      if (now === undefined || markOfTree(now) !== markOfTree(next)) continue
      anchorsAfter(this, now, next).moved.forEach(put)
      this.storyOf(block)?.change(block, () => [next])
    }
    if (first === undefined) stretches.forEach(follow)
    anchors.forEach(put)
    this.#calculated = undefined
    this.#stood.clear()
    this.#version++
    return before
  }
  readonly #stretch = ({ gone: [at, ...rest], xml }: SettledStretch, carry: (anchor: Anchor) => void): void => {
    const story = at === undefined ? undefined : this.storyOf(at), holder = at === undefined ? undefined : story?.pathTo(at).at(-2) ?? story?.container, beside = holder === undefined ? [] : elementsOf(holder).map(idOf), from = beside.indexOf(at)
    if (at === undefined || story === undefined || rest.some((id, i) => beside[from + i + 1] !== id)) return
    const next = readBlocks(xml)
    for (const p of next) { const id = idOf(p), now = id === undefined || (id !== at && !rest.includes(id)) ? undefined : this.find(id); if (now !== undefined) anchorsAfter(this, now, p).moved.forEach(carry) }
    for (const id of rest) story.change(id, () => [])
    story.change(at, () => next)
  }
  readonly change = (id: BlockId, change: (e: Element) => Element): void => {
    const story = this.#must(this.storyOf(id)), before = story.find(id)
    let after: Element | undefined
    story.change(id, (e) => [after = change(e)])
    if (before === undefined || after === undefined || sameTree(before, after)) return
    if (this.holds(before).fields) for (const p of this.paragraphsOf(before)) { const own = idOf(p); if (own !== undefined && this.holds(p).fields && !this.#stood.has(own)) this.#stood.set(own, p) }
    this.#did({ kind: 'instead', of: idOf(after) ?? id, was: markOfTree(after), xml: keptXml(before) })
  }
  readonly take = (ids: readonly BlockId[]): void => {
    for (const id of ids) {
      const story = this.#must(this.storyOf(id)), parent = story.pathTo(id).at(-2) ?? story.container, inside = idOf(parent) ?? story.id, all = elementsOf(parent), at = all.findIndex((e) => idOf(e) === id), before = all[at]
      const after = all.slice(0, Math.max(0, at)).findLast((e) => idOf(e) !== undefined)
      if (before === undefined) throw new Error('That block is not in this document')
      story.change(id, () => [])
      this.#did({ kind: 'put', inside, after: after === undefined ? null : idOf(after) ?? null, near: neighboursAt(all, at, at + 1), xml: keptBlocks([before]) })
    }
  }
  readonly put = (inside: BlockId, after: BlockId | null, blocks: readonly Element[]): void => {
    if (blocks.length === 0) return
    this.#checkSeat(inside, after)
    this.#seat(inside, after, blocks)
    this.#did({ kind: 'take', ids: blocks.flatMap((b) => { const id = idOf(b); return id === undefined ? [] : [id] }) })
  }
  readonly move = (ids: readonly BlockId[], inside: BlockId, after: BlockId | null): void => {
    let left = ids, behind = after
    this.#checkSeat(inside, after)
    while (left.length > 0) {
      const { run, seat, near } = this.#together(left), last = run.at(-1) ?? null
      left = left.slice(run.length)
      if (seat.inside !== inside || seat.after !== behind) {
        const going = new Set<BlockId | undefined>(run), taken: Element[] = []
        this.#must(this.storyOf(seat.inside)).change(seat.inside, (e) => [withChildren(e, e.children.filter((c) => { const goes = typeof c !== 'string' && going.has(idOf(c)); if (goes) taken.push(c); return !goes }))])
        this.#seat(inside, behind, taken)
        this.#did({ kind: 'move', ids: run, ...seat, near })
      }
      behind = last
    }
  }
  readonly putPart = (path: string, next: Part | undefined, shared?: number): void => {
    const before = this.#parts.get(path), tree = this.tree(path), users = this.#users.ofPart(this, path)
    if (stays(before, next, users, shared)) return
    this.#resources++
    if (next === undefined) this.#parts.delete(path); else this.#parts.set(path, next)
    this.#stories.delete(path)
    if (next !== undefined) this.#tell(path, next)
    this.#did({ kind: 'part', path: PartPath.parse(path), ...sharing(before, next, users), part: before === undefined ? null : {
      type: UserText.parse(before.type), relations: before.relations.map(storedRelation), ...(before.content.kind === 'bytes' ? { base64: KeptBytes.parse(base64(before.content.bytes)) } : { xml: keptXml(tree ?? before.content.tree) }),
    } })
  }
  readonly relate = (path: string, id: string, to: Omit<Relation, 'id'> | undefined, shared?: number): void => {
    const part = this.#must(this.#parts.get(path)), before = part.relations.find((r) => r.id === id), next = to === undefined ? undefined : { id, type: to.type, target: to.target, external: to.external }
    if (stays(before, next, shared === undefined ? 0 : this.#users.ofRelation(this, path, id), shared)) return
    const relations = next === undefined ? part.relations.filter((r) => r !== before) : before === undefined ? [...part.relations, next] : part.relations.map((r) => (r === before ? next : r))
    this.#parts.set(path, { ...part, relations })
    this.#resources++
    this.#did({ kind: 'relation', path: PartPath.parse(path), id: SlotKey.parse(id), to: before === undefined ? null : storedRelation(before), ...sharing(before, next, before === undefined ? this.#users.ofRelation(this, path, id) : 0) })
  }
  readonly putSlot = (path: string, key: string, next: Element | undefined, shared?: number): void => {
    const part = this.#must(this.#parts.get(path)), tree = this.#must(treeIn(part)), before = elementsOf(tree).find((e) => keyOf(e) === key), users = before === undefined || next === undefined ? this.#users.ofSlot(this, key) : 0
    if (stays(before, next, users, shared)) return
    const changed = next === undefined ? { ...tree, children: tree.children.filter((c) => c !== before) } : before === undefined ? add(tree, next) : { ...tree, children: tree.children.map((c) => (c === before ? next : c)) }
    this.#parts.set(path, { ...part, content: { kind: 'tree', tree: changed } })
    this.#did({ kind: 'slot', path: PartPath.parse(path), key: SlotKey.parse(key), xml: before === undefined ? null : keptXml(before), ...sharing(before, next, users) })
  }
  readonly putLink = (id: LinkId, next: Link | undefined): void => { this.#did({ kind: 'link', id, link: this.margin.putLink(id, next) ?? null }) }

  readonly putAnchor = (anchor: Anchor): void => { const before = setAnchor(this.margin, anchor); if (before !== undefined) this.#did({ kind: 'anchor', ...before }) }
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
  readonly putSource = (id: SourceId, next: Source | undefined): void => { this.#did({ kind: 'source', id, source: this.margin.putSource(id, next) ?? null }) }

  readonly followChart = (step: ChartStep): void => {
    const back: ChartStep[] = []
    this.record(() => { back.push(applyChartStep(chartsWritten(this), step)) })
    for (const undo of back) this.#did({ kind: 'chart', step: undo })
  }

  #together(ids: readonly BlockId[]): { readonly run: readonly BlockId[]; readonly seat: Seat; readonly near: Neighbours } {
    const [first] = ids, story = this.#must(first === undefined ? undefined : this.storyOf(first)), parent = first === undefined ? story.container : story.pathTo(first).at(-2) ?? story.container, all = elementsOf(parent), at = all.findIndex((e) => idOf(e) === first), behind = all.slice(0, Math.max(0, at)).findLast((e) => idOf(e) !== undefined)
    let length = 1
    while (length < ids.length && idOf(all[at + length] ?? parent) === ids[length]) length++
    return { run: ids.slice(0, length), seat: { inside: idOf(parent) ?? story.id, after: behind === undefined ? null : idOf(behind) ?? null }, near: neighboursAt(all, at, at + length) }
  }
  #checkSeat(inside: BlockId, after: BlockId | null): void { if (after !== null && after !== inside && holderOf(this, after) !== inside) throw new Error('That is not in this document') }
  #seat(inside: BlockId, after: BlockId | null, blocks: readonly Element[]): void {
    const story = this.#must(this.storyOf(inside))
    if (after !== null && after !== inside) story.change(after, (e) => [e, ...blocks])
    else story.change(inside, (e) => { const first = e.children.findIndex((c) => typeof c !== 'string' && !/Pr$|^w:tblGrid$/.test(c.name) || (typeof c !== 'string' && c.name === 'w:sectPr')), at = first < 0 ? e.children.length : first; return [{ ...e, children: [...e.children.slice(0, at), ...blocks, ...e.children.slice(at)] }] })
  }
  #did(step: Step): void { this.#version++; this.#recording?.unshift(step) }
  #must<T>(found: T | undefined): T {
    if (found === undefined) throw new Error('That is not in this document')
    return found
  }
  #tell(path: string, part: Part): void { if (part.content.kind === 'tree' && storyNames.has(part.content.tree.name)) this.#stories.set(path, new Story(PartPath.parse(path), part.content.tree)) }
  #relatedTree(kind: keyof typeof relationTypes): Element | undefined { const path = this.related(kind); return path === undefined ? undefined : treeIn(this.#parts.get(path)) }
  #count(): Numbers {
    if (this.#counted?.version !== this.#version) this.#counted = lasting(this.#version, referenceNumbers(this))
    return this.#counted.value
  }
  #contents(): Contents {
    if (this.#contentsThen?.version !== this.#version) this.#contentsThen = lasting(this.#version, contentsNow(this))
    return this.#contentsThen.value
  }
}
const sharing = (before: unknown, next: unknown, users: number) => (before === undefined ? { shared: Amount.parse(users) } : next === undefined ? { shared: Amount.parse(0) } : {})
const stays = (before: unknown, next: unknown, users: number, shared: number | undefined): boolean => shared !== undefined && before !== undefined && (next !== undefined || users > shared)
const storedRelation = (r: Relation) => ({ id: SlotKey.parse(r.id), type: UserText.parse(r.type), target: UserText.parse(r.target), external: r.external })
