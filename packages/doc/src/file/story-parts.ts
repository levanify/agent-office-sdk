import type { Edges, Line } from '../model/lines.ts'
import type { ListLabel } from '../model/numbering.ts'
import type { ParagraphFormat } from '../model/paragraph-format.ts'
import type { RunFormat } from '../model/run-format.ts'
import type { Style } from '../model/style-sheet.ts'

export interface StoryText {
  readonly kind: 'text'
  readonly text: string
  readonly look: RunFormat
  readonly style: string | undefined
  readonly link: string | undefined
}
export interface StoryField {
  readonly kind: 'page' | 'pages'
  readonly text: string
  readonly look: RunFormat
  readonly style: string | undefined
}
export interface StoryPicture {
  readonly kind: 'picture'
  readonly path: string
  readonly type: string
  readonly bytes: Uint8Array
  readonly width: number
  readonly height: number
  readonly description: string
  readonly link: string | undefined
}
export interface StoryNote {
  readonly kind: 'footnote' | 'endnote'
  readonly blocks: readonly StoryBlock[]
}
export type StoryPiece = StoryText | StoryField | StoryPicture | StoryNote
export interface StoryParagraph {
  readonly kind: 'paragraph'
  readonly format: ParagraphFormat
  readonly look: RunFormat
  readonly style: Style | undefined
  readonly label: ListLabel | undefined
  readonly marks: readonly string[]
  readonly startsPage: boolean
  readonly pieces: readonly StoryPiece[]
}
export interface StoryCell {
  readonly column: number
  readonly wide: number
  readonly tall: number
  readonly fill: string | undefined
  readonly stands: 'top' | 'middle' | 'bottom'
  readonly padding: Edges<number>
  readonly lines: Edges<Line | undefined>
  readonly blocks: readonly StoryBlock[]
}
export interface StoryRow {
  readonly heading: boolean
  readonly height: number | undefined
  readonly exact: boolean
  readonly cells: readonly StoryCell[]
}
export interface StoryTable {
  readonly kind: 'table'
  readonly startsPage: boolean
  readonly align: 'left' | 'center' | 'right'
  readonly widths: readonly number[]
  readonly rows: readonly StoryRow[]
}
export type StoryBlock = StoryParagraph | StoryTable
export interface StoryPage {
  readonly width: number
  readonly height: number
  readonly top: number
  readonly right: number
  readonly bottom: number
  readonly left: number
  readonly header: number
  readonly footer: number
}
export interface StoryEdge {
  readonly usual: readonly StoryBlock[]
  readonly first: readonly StoryBlock[] | undefined
  readonly even: readonly StoryBlock[] | undefined
}
export interface WrittenStory {
  readonly page: StoryPage
  readonly blocks: readonly StoryBlock[]
  readonly header: StoryEdge
  readonly footer: StoryEdge
}
