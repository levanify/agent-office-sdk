import type { KeptXml, Place } from '@office/core'
import type { HasMargin, Margin, Media } from '@office/draw'
import type { Element, Relation } from '@office/ooxml'
import type { ContentsField } from './contents-lines.ts'
import type { Block, Section } from './flow.ts'
import type { Formatting } from './formatting.ts'
import type { BlockId, PartPath } from './ids.ts'
import type { Inline } from './inline.ts'
import type { ListLabel } from './numbering.ts'
import type { Part, relationTypes } from './parts.ts'
import type { ShownMemory } from './shown-memory.ts'
import type { Story, StoryReader } from './story.ts'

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
  readonly treeOf: (step: { readonly xml: KeptXml }) => Element
  readonly part: (path: string) => Part | undefined
  readonly tree: (path: string) => Element | undefined
  readonly related: (kind: keyof typeof relationTypes) => string | undefined
  readonly relation: (path: string, id: string | undefined) => Relation | undefined
  readonly original: (path: string) => Uint8Array | undefined
  readonly media: (path: string) => Media | undefined
  readonly chart: (path: string) => Element | undefined
}
export interface Holds {
  readonly fields: boolean
  readonly bookmarks: boolean
  readonly notes: boolean
  readonly objects: boolean
  readonly contents: boolean
}
export interface DocStories extends DocReader {
  readonly margin: Margin
  readonly storyOf: (id: BlockId) => Story | undefined
}
