import type { FontBook, PageDrawing, Paragraph, ParagraphCache } from '@office/draw'
import type { Element, Node } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import type { Formatting } from '../model/formatting.ts'
import type { BlockId } from '../model/ids.ts'
import type { StyleLayers } from '../model/style-sheet.ts'
import type { ListLabel } from '../model/numbering.ts'
import type { ShownParagraph } from './shown-paragraph.ts'
import type { Filled, Queue } from './fill-column.ts'
import type { KnownTable } from './kept-rows.ts'
import type { Foot } from './note-area.ts'
import type { BlockStrips, Carry, PlacedStrip, RowStrip, Stack, Strip } from './strips.ts'
import type { Typed } from './typing.ts'

export interface PagePlaced extends PlacedStrip {
  readonly flow: number
}
export interface NoteRule {
  readonly x: number
  readonly y: number
  readonly width: number
}
export interface PageParts {
  readonly body: readonly PagePlaced[]
  readonly notes: readonly PagePlaced[]
  readonly header: readonly PlacedStrip[]
  readonly footer: readonly PlacedStrip[]
  readonly rules: readonly NoteRule[]
}
export interface Whereabouts {
  readonly page: string
  readonly section: string
  readonly sectionPages: string
}
export interface FieldValues {
  readonly at: (block: BlockId | undefined) => Whereabouts
  readonly pages: () => string
  readonly pageOf: (bookmark: string) => string | undefined
}
export interface KnownParagraph {
  readonly hyphenation: Paragraph['hyphenation']
  readonly from: unknown
  readonly inside: StyleLayers
  readonly byKey: Kept<string, ShownParagraph>
}
export class Kept<K, V> {
  readonly #all = new Map<K, V>()
  get size(): number {
    return this.#all.size
  }
  readonly get = (key: K): V | undefined => this.#all.get(key)
  readonly keep = (key: K, value: V): void => {
    this.#all.set(key, value)
  }
}
export interface LayoutMemory {
  readonly cache: ParagraphCache
  readonly paragraphs: WeakMap<Element, KnownParagraph>
  readonly drawn: Kept<number, DrawnPage>
  readonly blocks: WeakMap<Element, readonly KnownBlock[]>
  readonly fills: WeakMap<Strip, readonly KnownFill[]>
  readonly edges: WeakMap<readonly Node[], Kept<string, KnownEdge>>
  readonly blocksIn: WeakMap<Filled, ReadonlySet<BlockId>>
  readonly rules: WeakMap<Element, LayoutRules>
  readonly tables: WeakMap<Element, KnownTable>
  readonly splits: WeakMap<RowStrip, KnownSplit>
}
export interface KnownSplit {
  readonly room: number
  readonly halves: readonly [RowStrip, RowStrip] | undefined
}
export interface KnownBlock {
  readonly previous: Element | undefined
  readonly next: Element | undefined
  readonly carry: Carry
  readonly width: number
  readonly formatting: Formatting
  readonly rules: LayoutRules
  readonly inside: StyleLayers
  readonly on: string | undefined
  readonly path: string
  readonly cell: boolean
  readonly grid: number | undefined
  readonly noteShown: string
  readonly labels: ReadonlyMap<BlockId, ListLabel>
  readonly words: string
  readonly made: BlockStrips
}
export interface KnownFill {
  readonly how: string
  readonly rest: Strip | undefined
  readonly feet: readonly Foot[]
  readonly strips: readonly (Strip | undefined)[]
  readonly notes: readonly Foot[]
  readonly filled: FilledPage
  readonly by: number
}
export interface FilledPage {
  readonly columns: readonly Filled[]
  readonly queue: Queue
  readonly ended: 'page' | undefined
  readonly looked: number
}
export interface KnownEdge {
  readonly formatting: Formatting
  readonly rules: LayoutRules
  readonly labels: ReadonlyMap<BlockId, ListLabel>
  readonly resources: number
  readonly stack: Stack
}
export interface DrawnPage {
  readonly border: string | undefined
  readonly parts: PageParts
  readonly drawing: PageDrawing
}
export interface LayoutWork {
  readonly continuous?: true
  readonly doc: DocReader
  readonly memory: LayoutMemory
  readonly values: FieldValues
  readonly noteNumbers: ReadonlyMap<string, string>
  readonly noteShown: string
  readonly inside: StyleLayers
  readonly on: string | undefined
  readonly path: string
  readonly cell: boolean
  readonly grid: number | undefined
  readonly rules: LayoutRules
  readonly typed: Typed | undefined
  readonly stack: (blocks: readonly Element[], width: number, work: LayoutWork) => Stack
}
export interface LayoutRules {
  readonly hyphenation?: Paragraph['hyphenation']
  readonly version: number
  readonly gapsAdd: boolean
  readonly tabEvery: number
  readonly gridInTables: boolean
  readonly justify: NonNullable<Paragraph['justify']>
  readonly even: boolean
}
export const fontsOf = (work: LayoutWork): FontBook => work.memory.cache.fonts
