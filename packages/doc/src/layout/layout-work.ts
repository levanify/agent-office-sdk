import type { FontBook, PageDrawing, Paragraph, ParagraphCache } from '@office/draw'
import type { Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import type { Formatting } from '../model/formatting.ts'
import type { BlockId } from '../model/ids.ts'
import type { StyleLayers } from '../model/style-sheet.ts'
import type { ShownParagraph } from './shown-paragraph.ts'
import type { PlacedStrip, Stack } from './strips.ts'

export interface PageParts { readonly body: readonly PlacedStrip[]; readonly notes: readonly PlacedStrip[]; readonly edges: readonly PlacedStrip[]; readonly rules: readonly { readonly x: number; readonly y: number }[] }
export interface Whereabouts { readonly page: string; readonly section: string; readonly sectionPages: string }
export interface FieldValues { readonly at: (block: BlockId | undefined) => Whereabouts; readonly pages: () => string; readonly pageOf: (bookmark: string) => string | undefined }
export interface KnownParagraph { readonly from: unknown; readonly inside: StyleLayers; readonly byKey: Kept<string, ShownParagraph> }
export class Kept<K, V> {
  readonly #all = new Map<K, V>()
  get size(): number { return this.#all.size }
  readonly get = (key: K): V | undefined => this.#all.get(key)
  readonly keep = (key: K, value: V): void => { this.#all.set(key, value) }
}
export interface LayoutMemory { readonly cache: ParagraphCache; readonly paragraphs: WeakMap<Element, KnownParagraph>; readonly looks: WeakMap<Formatting, ReadonlyMap<string, StyleLayers>>; readonly drawn: Kept<number, DrawnPage> }
export interface DrawnPage { readonly parts: PageParts; readonly drawing: PageDrawing }
export interface LayoutWork {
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
  readonly stack: (blocks: readonly Element[], width: number, work: LayoutWork) => Stack
}
export interface LayoutRules { readonly version: number; readonly gapsAdd: boolean; readonly tabEvery: number; readonly gridInTables: boolean; readonly justify: NonNullable<Paragraph['justify']>; readonly even: boolean }
export const fontsOf = (work: LayoutWork): FontBook => work.memory.cache.fonts
