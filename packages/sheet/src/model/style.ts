import { z } from 'zod'
import { Amount, lastingText, UserText, record, type LastingTextSchema } from '@office/core'

export const FixedColour: LastingTextSchema<'FixedColour'> = lastingText('FixedColour', 7, /^#[0-9A-F]{6}$/)
export type FixedColour = z.infer<typeof FixedColour>
export const Colour = z.union([record({ theme: Amount, tint: Amount.optional() }), record({ rgb: FixedColour }), record({ indexed: Amount }), record({ auto: z.literal(true) })])
export type Colour = z.infer<typeof Colour>
export const Font = record({
  name: UserText, size: Amount, bold: z.boolean(), italic: z.boolean(), strike: z.boolean(), underline: z.enum(['none', 'single', 'double', 'singleAccounting', 'doubleAccounting']),
  raised: z.enum(['none', 'superscript', 'subscript']), colour: Colour.optional(), scheme: z.enum(['major', 'minor']).optional(),
})
export type Font = z.infer<typeof Font>
export const patterns = ['none', 'solid', 'gray125', 'gray0625', 'darkGray', 'mediumGray', 'lightGray', 'darkHorizontal', 'darkVertical', 'darkDown', 'darkUp', 'darkGrid', 'darkTrellis', 'lightHorizontal', 'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis', 'gradient'] as const
export const Fill = record({ pattern: z.enum(patterns), colour: Colour.optional(), back: Colour.optional() })
export type Fill = z.infer<typeof Fill>
export const lineKinds = ['none', 'thin', 'medium', 'thick', 'dashed', 'dotted', 'double', 'hair', 'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot'] as const
export const Line = record({ kind: z.enum(lineKinds), colour: Colour.optional() })
export type Line = z.infer<typeof Line>
export const Borders = record({ left: Line.optional(), right: Line.optional(), top: Line.optional(), bottom: Line.optional(), diagonal: Line.optional(), up: z.boolean().optional(), down: z.boolean().optional() })
export type Borders = z.infer<typeof Borders>
export const Alignment = record({
  across: z.enum(['general', 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed']), down: z.enum(['top', 'center', 'bottom', 'justify', 'distributed']),
  wrap: z.boolean(), shrink: z.boolean(), indent: Amount, turn: Amount,
})
export type Alignment = z.infer<typeof Alignment>
export const CellStyle = record({
  numberFormat: UserText, font: Font, fill: Fill, borders: Borders, alignment: Alignment, locked: z.boolean(), hidden: z.boolean(),
  named: UserText.optional(), fromFile: Amount.optional(), quoted: z.boolean().optional(),
})
export type CellStyle = z.infer<typeof CellStyle>

export class StyleTable {
  readonly #styles: CellStyle[]
  readonly #known: Map<string, number>
  constructor(styles: readonly CellStyle[]) {
    this.#styles = [...styles]
    this.#known = new Map(styles.map((s, i): readonly [string, number] => [JSON.stringify(s), i]).reverse())
  }
  get all(): readonly CellStyle[] { return this.#styles }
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
    const key = JSON.stringify(style), known = this.#known.get(key)
    if (known !== undefined) return known
    this.#styles.push(style)
    this.#known.set(key, this.#styles.length - 1)
    return this.#styles.length - 1
  }
}
export const plainStyle = (name = 'Calibri', size = 11): CellStyle => CellStyle.parse({
  numberFormat: 'General', font: { name, size, bold: false, italic: false, strike: false, underline: 'none', raised: 'none', colour: { theme: 1 }, scheme: 'minor' },
  fill: { pattern: 'none' }, borders: {}, alignment: { across: 'general', down: 'bottom', wrap: false, shrink: false, indent: 0, turn: 0 }, locked: true, hidden: false,
})
