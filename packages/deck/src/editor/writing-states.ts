import type { RawEdit } from '@office/core'
import type { OverLink, Spot, WrittenText } from '@office/draw/editor'
import type { LaidText } from '../layout/shape-text.ts'
import type { TextLook } from './look.ts'
import type { SlidePage } from './page-drawings.ts'

export type Style = Readonly<Record<string, unknown>>
export interface NextStyle {
  readonly style: Style
  readonly look: Partial<TextLook>
  readonly at: Spot
}
export interface Offered {
  readonly by: object | undefined
  readonly next: NextStyle | undefined
  readonly version: number
  readonly edits: readonly RawEdit[]
  readonly link: OverLink | undefined
  readonly key: object
}
export interface Written {
  readonly page: SlidePage | undefined
  readonly text: WrittenText
  readonly laid: LaidText | undefined
}
