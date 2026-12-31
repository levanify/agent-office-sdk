import { Schema } from 'effect'
import { Amount, lastingText, UserText, record, type LastingTextSchema, ownData } from '@office/core'

export const FixedColour: LastingTextSchema<'FixedColour'> = lastingText('FixedColour', 7, /^#[0-9A-F]{6}$/)
export type FixedColour = typeof FixedColour.Type
export const Colour = Schema.Union([
  record({ theme: Amount, tint: Schema.optional(Amount) }),
  record({ rgb: FixedColour }),
  record({ indexed: Amount }),
  record({ auto: Schema.Literal(true) }),
])
export type Colour = typeof Colour.Type
export const Font = record({
  name: UserText,
  size: Amount,
  bold: Schema.Boolean,
  italic: Schema.Boolean,
  strike: Schema.Boolean,
  underline: Schema.Literals(['none', 'single', 'double', 'singleAccounting', 'doubleAccounting']),
  raised: Schema.Literals(['none', 'superscript', 'subscript']),
  colour: Schema.optional(Colour),
  scheme: Schema.optional(Schema.Literals(['major', 'minor'])),
})
export type Font = typeof Font.Type
export const patterns = [
  'none',
  'solid',
  'gray125',
  'gray0625',
  'darkGray',
  'mediumGray',
  'lightGray',
  'darkHorizontal',
  'darkVertical',
  'darkDown',
  'darkUp',
  'darkGrid',
  'darkTrellis',
  'lightHorizontal',
  'lightVertical',
  'lightDown',
  'lightUp',
  'lightGrid',
  'lightTrellis',
  'gradient',
] as const
export const Fill = record({
  pattern: Schema.Literals(patterns),
  colour: Schema.optional(Colour),
  back: Schema.optional(Colour),
})
export type Fill = typeof Fill.Type
export const lineKinds = [
  'none',
  'thin',
  'medium',
  'thick',
  'dashed',
  'dotted',
  'double',
  'hair',
  'mediumDashed',
  'dashDot',
  'mediumDashDot',
  'dashDotDot',
  'mediumDashDotDot',
  'slantDashDot',
] as const
export const Line = record({ kind: Schema.Literals(lineKinds), colour: Schema.optional(Colour) })
export type Line = typeof Line.Type
export const Borders = record({
  left: Schema.optional(Line),
  right: Schema.optional(Line),
  top: Schema.optional(Line),
  bottom: Schema.optional(Line),
  diagonal: Schema.optional(Line),
  up: Schema.optional(Schema.Boolean),
  down: Schema.optional(Schema.Boolean),
})
export type Borders = typeof Borders.Type
export const Alignment = record({
  across: Schema.Literals(['general', 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed']),
  down: Schema.Literals(['top', 'center', 'bottom', 'justify', 'distributed']),
  wrap: Schema.Boolean,
  shrink: Schema.Boolean,
  indent: Amount,
  turn: Amount,
})
export type Alignment = typeof Alignment.Type
export const CellStyle = record({
  numberFormat: UserText,
  font: Font,
  fill: Fill,
  borders: Borders,
  alignment: Alignment,
  locked: Schema.Boolean,
  hidden: Schema.Boolean,
  named: Schema.optional(UserText),
  fromFile: Schema.optional(Amount),
  quoted: Schema.optional(Schema.Boolean),
})
const readCellStyle = ownData(CellStyle)
export type CellStyle = typeof CellStyle.Type

export class StyleTable {
  readonly #styles: CellStyle[]
  readonly #known: Map<string, number>
  constructor(styles: readonly CellStyle[]) {
    this.#styles = [...styles]
    this.#known = new Map(styles.map((s, i): readonly [string, number] => [JSON.stringify(s), i]).reverse())
  }
  get all(): readonly CellStyle[] {
    return this.#styles
  }
  at(n: number): CellStyle {
    const style = this.#styles[n] ?? this.#styles[0]
    if (style === undefined) throw new Error('A workbook has at least one style')
    return style
  }
  checkpoint(): () => void {
    const length = this.#styles.length
    return () => {
      while (this.#styles.length > length) this.#known.delete(JSON.stringify(this.#styles.pop()))
    }
  }
  numberFor(style: CellStyle): number {
    const key = JSON.stringify(style),
      known = this.#known.get(key)
    if (known !== undefined) return known
    this.#styles.push(style)
    this.#known.set(key, this.#styles.length - 1)
    return this.#styles.length - 1
  }
}
export const plainStyle = (name = 'Calibri', size = 11): CellStyle =>
  readCellStyle({
    numberFormat: 'General',
    font: {
      name,
      size,
      bold: false,
      italic: false,
      strike: false,
      underline: 'none',
      raised: 'none',
      colour: { theme: 1 },
      scheme: 'minor',
    },
    fill: { pattern: 'none' },
    borders: {},
    alignment: { across: 'general', down: 'bottom', wrap: false, shrink: false, indent: 0, turn: 0 },
    locked: true,
    hidden: false,
  })
