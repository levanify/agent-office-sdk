import type { Instruction, LaidParagraph } from '@office/draw'
import type { Element } from '@office/ooxml'
import type { BlockId } from '../model/ids.ts'
import type { Borders, Edges, Line } from '../model/lines.ts'
import type { MarginNumber } from './line-numbers.ts'
import type { ShownParagraph } from './shown-paragraph.ts'

export interface DrawingName {
  readonly number: string
  readonly chart: boolean
}
export interface Floating {
  readonly name: DrawingName | undefined
  readonly anchor: Element
  readonly width: number
  readonly height: number
  readonly behind: boolean
  readonly draw: (x: number, y: number) => readonly Instruction[]
}
export interface Dress {
  readonly fill: string | undefined
  readonly borders: Borders
  readonly from: number
  readonly to: number
}
interface Common {
  readonly height: number
  readonly before: number
  readonly glued: boolean
  readonly notes: readonly string[]
  readonly starts: boolean
  readonly ends: 'page' | 'column' | undefined
}
export interface TextStrip extends Common {
  readonly kind: 'text'
  readonly block: BlockId | undefined
  readonly text: ShownParagraph
  readonly laid: LaidParagraph
  readonly line: number
  readonly counter?: MarginNumber
  readonly lead: number
  readonly room: number
  readonly left: number
  readonly dress: Dress | undefined
  readonly opens: boolean
  readonly closes: boolean
  readonly floats: readonly Floating[]
}
export interface PlacedStrip {
  readonly strip: Strip
  readonly x: number
  readonly y: number
  readonly repeated?: true
  readonly brokeKeep?: true
}
export interface CellPart {
  readonly block: BlockId | undefined
  readonly column: number
  readonly columns: number
  readonly x: number
  readonly width: number
  readonly fill: string | undefined
  readonly lines: Edges<Line | undefined>
  readonly top: number
  readonly bottom: number
  readonly left: number
  readonly inside: readonly PlacedStrip[]
  readonly joined: boolean
}
export interface TableRun {
  readonly block: BlockId | undefined
  readonly headers: readonly RowStrip[]
  readonly notExact: readonly string[]
}
export interface RowStrip extends Common {
  readonly kind: 'row'
  readonly table: TableRun
  readonly index: number
  readonly cells: readonly CellPart[]
  readonly whole: boolean
}
export type Strip = TextStrip | RowStrip
export interface Barrier {
  readonly from: number
  readonly to: number
}
export interface Floats {
  readonly left: number
  readonly right: number
  readonly until: number
  readonly barriers: readonly Barrier[]
}
export interface Carry {
  readonly after: number
  readonly floats: Floats
}
export interface BlockStrips {
  readonly strips: readonly Strip[]
  readonly carry: Carry
}
export interface Stack {
  readonly strips: readonly Strip[]
  readonly after: number
  readonly height: number
}

export function placedDown(strips: readonly Strip[]): {
  readonly placed: readonly PlacedStrip[]
  readonly height: number
} {
  const placed: PlacedStrip[] = []
  let y = 0
  for (const strip of strips) {
    y += strip.before
    placed.push({ strip, x: 0, y })
    y += strip.height
  }
  return { placed, height: y }
}
