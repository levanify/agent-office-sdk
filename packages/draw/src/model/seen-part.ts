import type { Frame, Media, PageDrawing } from './drawing.ts'

export interface Wording {
  readonly size: number
  readonly bold: boolean
  readonly align: 'left' | 'centre' | 'right' | 'justify'
  readonly anchor?: 'middle' | 'bottom'
}
export interface TextSpot {
  readonly id: string
  readonly place: string
  readonly kind: string
  readonly frame: Frame
  readonly text: string
  readonly wording: Wording
  readonly linked?: true
  readonly why?: string
}
export interface GridLine {
  readonly name: string
  readonly at: number
  readonly size: number
}
export interface GridCell {
  readonly at: string
  readonly shown: string
  readonly value?: string | number | boolean | null
  readonly formula?: string
  readonly format?: string
  readonly quoted?: true
  readonly across?: number
  readonly down?: number
  readonly why?: string
}
export interface Grid {
  readonly sheet: string
  readonly rows: readonly GridLine[]
  readonly columns: readonly GridLine[]
  readonly cells: readonly GridCell[]
  readonly date1904: boolean
}
export interface Turns {
  readonly number: number
  readonly of: number
  readonly before?: string
  readonly after?: string
}
export interface Further {
  readonly above?: string
  readonly below?: string
  readonly left?: string
  readonly right?: string
}
interface Seen {
  readonly place: string
  readonly name: string
  readonly page: PageDrawing
  readonly media: (name: string) => Media | undefined
  readonly turns: Turns
  readonly about?: string
}
export interface SeenSheet extends Seen {
  readonly kind: 'grid'
  readonly grid: Grid
  readonly further: Further
}
export interface SeenPage extends Seen {
  readonly kind: 'page'
  readonly spots: readonly TextSpot[]
}
export type SeenPart = SeenSheet | SeenPage
