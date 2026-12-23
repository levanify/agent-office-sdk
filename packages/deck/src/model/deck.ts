import { UserText } from '@office/core'
import { at, numberAt, type Element } from '@office/ooxml'
import { Margin, type ChartWriter, type HasCharts, type Media, type WritesCharts } from '@office/draw'
import { anchorFor } from './address.ts'
import { DeckCharts } from './charts.ts'
import { commentAddress, commentAnchor } from './comment-anchor.ts'
import { SlideId, seedOf, toPoints } from './ids.ts'
import { settledPart, treeOf, withTree, type Part } from './parts.ts'
import { withNoteIds } from './note-paragraphs.ts'
import { kindOfRelation } from './relations.ts'
import { withShapeIds } from './shape-tree.ts'
import type { Section, SlideEntry } from './slides.ts'

function withPartIds(tree: Element, entry: SlideEntry | undefined): Element {
  if (entry !== undefined) return withShapeIds(tree, seedOf(entry.id))
  return tree.name === 'p:notes' ? withNoteIds(tree) : tree
}

export interface DeckReader extends HasCharts<string> {
  readonly kind: 'deck'
  readonly title: string
  readonly savedTitle: string
  readonly main: string
  readonly size: { readonly width: number; readonly height: number }
  readonly slides: readonly SlideEntry[]
  readonly sections: readonly Section[]
  readonly paths: readonly string[]
  readonly slide: (id: SlideId) => SlideEntry | undefined
  readonly numberOf: (id: SlideId) => number | undefined
  readonly part: (path: string) => Part | undefined
  readonly settled: (path: string) => Part | undefined
  readonly tree: (path: string) => Element | undefined
  readonly related: (path: string, kind: string) => string | undefined
  readonly media: (path: string) => Media | undefined
  readonly copied: () => Deck
}
export interface DeckStart {
  readonly title: string
  readonly savedTitle: string
  readonly main: string
  readonly slides: readonly SlideEntry[]
  readonly sections: readonly Section[]
  readonly parts: ReadonlyMap<string, Part>
  readonly margin: Margin
}

export class Deck implements DeckReader, WritesCharts<string> {
  readonly kind = 'deck'
  readonly margin: Margin
  readonly charts: ChartWriter<string> = new DeckCharts(this)
  readonly savedTitle: string
  readonly main: string
  #title: string
  #slides: readonly SlideEntry[]
  #sections: readonly Section[]
  readonly #parts: Map<string, Part>
  readonly #trees = new Map<string, { readonly part: Part; readonly tree: Element }>()
  constructor(start: DeckStart) {
    this.#title = start.title
    this.savedTitle = start.savedTitle
    this.main = start.main
    this.#slides = start.slides
    this.#sections = start.sections
    this.#parts = new Map(start.parts)
    this.margin = start.margin
  }
  get title(): string {
    return this.#title
  }
  get slides(): readonly SlideEntry[] {
    return this.#slides
  }
  get sections(): readonly Section[] {
    return this.#sections
  }
  get paths(): readonly string[] {
    return [...this.#parts.keys()]
  }
  get size(): { readonly width: number; readonly height: number } {
    const size = at(this.tree(this.main), 'p:sldSz')
    return { width: toPoints(numberAt(size, 'cx') ?? 12_192_000), height: toPoints(numberAt(size, 'cy') ?? 6_858_000) }
  }
  readonly slide = (id: SlideId): SlideEntry | undefined => this.#slides.find((s) => s.id === id)
  readonly numberOf = (id: SlideId): number | undefined => {
    const index = this.#slides.findIndex((s) => s.id === id)
    return index < 0 ? undefined : index + 1
  }
  readonly part = (path: string): Part | undefined => this.#parts.get(path)
  readonly settled = (path: string): Part | undefined => {
    const part = this.#parts.get(path),
      entry = this.#slides.find((s) => s.path === path)
    return part === undefined ? undefined : settledPart(part, (tree) => withPartIds(tree, entry))
  }
  readonly tree = (path: string): Element | undefined => {
    const part = this.#parts.get(path)
    if (part === undefined) return undefined
    if (part.content.kind === 'tree') return part.content.tree
    if (part.content.bytes.length === 0) return undefined
    const known = this.#trees.get(path)
    if (known?.part === part) return known.tree
    const entry = this.#slides.find((s) => s.path === path),
      read = treeOf(part)
    const tree = withPartIds(read, entry)
    this.#trees.set(path, { part, tree })
    return tree
  }
  readonly related = (path: string, kind: string): string | undefined =>
    this.#parts.get(path)?.relations.find((r) => !r.external && kindOfRelation(r.type) === kind)?.target
  readonly media = (path: string): Media | undefined => {
    const part = this.#parts.get(path)
    return part?.content.kind === 'bytes' ? { bytes: part.content.bytes, type: part.type } : undefined
  }
  readonly anchorFor = (address: string): UserText | undefined => anchorFor(this, address)
  readonly commentAnchorFor = (address: string): UserText | undefined => commentAnchor(this, address)
  readonly addressOf = (anchor: UserText): string | undefined => commentAddress(this, anchor)

  readonly copied = (): Deck => {
    const copy = new Deck({
      title: this.#title,
      savedTitle: this.savedTitle,
      main: this.main,
      slides: this.#slides,
      sections: this.#sections,
      parts: this.#parts,
      margin: new Margin(this.margin.stored),
    })
    for (const [path, known] of this.#trees) copy.#trees.set(path, known)
    return copy
  }
  readonly rename = (title: string): string => {
    const before = this.#title
    this.#title = title
    return before
  }
  readonly putSlides = (next: readonly SlideEntry[]): readonly SlideEntry[] => {
    const before = this.#slides
    this.#slides = next
    return before
  }
  readonly putSections = (next: readonly Section[]): readonly Section[] => {
    const before = this.#sections
    this.#sections = next
    return before
  }
  readonly putPart = (path: string, next: Part | undefined): Part | undefined => {
    const before = this.#parts.get(path)
    if (next === undefined) this.#parts.delete(path)
    else this.#parts.set(path, next)
    this.#trees.delete(path)
    return before
  }
  readonly putTree = (path: string, next: Element): Element => {
    const part = this.#parts.get(path),
      before = this.tree(path)
    if (part === undefined || before === undefined) throw new Error('That part is not in this deck')
    this.#parts.set(path, withTree(part, next))
    this.#trees.delete(path)
    return before
  }
}
