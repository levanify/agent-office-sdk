import { record, refuse, UserText, Amount, type Refusal } from '@office/core'
import { z } from 'zod'
import {
  CellStyle,
  type Alignment,
  Colour,
  Fill,
  FixedColour,
  Font,
  Line,
  lineKinds,
  patterns,
  type Borders,
} from '../model/style.ts'
import { amount, without } from './lasting.ts'

export const themeNames = [
  'light1',
  'dark1',
  'light2',
  'dark2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hyperlink',
  'followedHyperlink',
] as const
const acrossKinds = ['general', 'left', 'centre', 'right', 'fill', 'justify', 'centreAcross', 'distributed'] as const,
  downKinds = ['top', 'middle', 'bottom', 'justify', 'distributed'] as const
const acrossInFile = {
    general: 'general',
    left: 'left',
    centre: 'center',
    right: 'right',
    fill: 'fill',
    justify: 'justify',
    centreAcross: 'centerContinuous',
    distributed: 'distributed',
  } as const,
  downInFile = {
    top: 'top',
    middle: 'center',
    bottom: 'bottom',
    justify: 'justify',
    distributed: 'distributed',
  } as const
export const acrossSaid = (inFile: Alignment['across']): (typeof acrossKinds)[number] =>
    acrossKinds.find((k) => acrossInFile[k] === inFile) ?? 'general',
  downSaid = (inFile: Alignment['down']): (typeof downKinds)[number] =>
    downKinds.find((k) => downInFile[k] === inFile) ?? 'bottom'
const share = z.number().min(0).max(1),
  fixed = z.string().regex(/^#[0-9A-Fa-f]{6}$/)
export const ColourInput = z
  .union([
    fixed.describe('A fixed colour, such as #1F4E79'),
    z.strictObject({ theme: z.enum(themeNames), lighter: share.optional(), darker: share.optional() }),
  ])
  .describe('Prefer one of the theme, such as {"theme":"accent1","lighter":0.4}')
export type ColourInput = z.infer<typeof ColourInput>
export function colourOf(asked: ColourInput): Colour {
  if (typeof asked === 'string') return { rgb: FixedColour.parse(asked.toUpperCase()) }
  const tint = asked.lighter ?? -(asked.darker ?? 0)
  return { theme: amount(themeNames.indexOf(asked.theme)), ...(tint === 0 ? {} : { tint: amount(tint) }) }
}
export const LineInput = z
  .union([z.enum(lineKinds), z.strictObject({ kind: z.enum(lineKinds), colour: ColourInput.optional() })])
  .nullable()
  .describe('A line such as thin, or {"kind":"thin","colour":{"theme":"accent1"}}. null removes it')
const lineOf = (line: z.infer<typeof LineInput>): Line =>
  line === null
    ? { kind: 'none' }
    : typeof line === 'string'
      ? { kind: line, ...(line === 'none' ? {} : { colour: { auto: true } as const }) }
      : { kind: line.kind, colour: line.colour === undefined ? { auto: true } : colourOf(line.colour) }

export const StyleInput = z.strictObject({
  font: z
    .strictObject({
      name: z.string().min(1).max(31),
      size: z.number().min(1).max(409),
      bold: z.boolean(),
      italic: z.boolean(),
      strike: z.boolean(),
      underline: z.enum(['none', 'single', 'double', 'singleAccounting', 'doubleAccounting']),
      raised: z.enum(['none', 'superscript', 'subscript']),
      colour: ColourInput.nullable(),
    })
    .partial()
    .optional(),
  fill: z
    .union([
      ColourInput,
      z.strictObject({ pattern: z.enum(patterns), colour: ColourInput.optional(), back: ColourInput.optional() }),
    ])
    .nullable()
    .optional()
    .describe('The colour behind the cells. null removes it'),
  borders: z
    .strictObject({
      all: LineInput,
      outline: LineInput,
      inside: LineInput,
      left: LineInput,
      right: LineInput,
      top: LineInput,
      bottom: LineInput,
      diagonalUp: LineInput,
      diagonalDown: LineInput,
    })
    .partial()
    .optional(),
  numberFormat: z
    .string()
    .max(255)
    .nullable()
    .optional()
    .describe('An Excel number format, such as #,##0.0 or 0.0%. null gives General'),
  alignment: z
    .strictObject({
      across: z.enum(acrossKinds),
      down: z.enum(downKinds),
      wrap: z.boolean(),
      shrink: z.boolean(),
      indent: z.int().min(0).max(250),
      turn: z
        .union([z.int().min(0).max(180), z.literal(255)])
        .describe('Degrees up to 90. 91 to 180 turn down, and 255 stacks the letters'),
    })
    .partial()
    .optional(),
  locked: z.boolean().optional().describe('Only matters on a protected sheet'),
  hidden: z.boolean().optional().describe('Hides the formula on a protected sheet'),
})
export type StyleInput = z.infer<typeof StyleInput>
const Sides = record({
  left: Line.optional(),
  right: Line.optional(),
  top: Line.optional(),
  bottom: Line.optional(),
  across: Line.optional(),
  down: Line.optional(),
  up: Line.optional(),
  falling: Line.optional(),
})
export const StyleChange = record({
  font: record({
    name: UserText.optional(),
    size: Amount.optional(),
    bold: z.boolean().optional(),
    italic: z.boolean().optional(),
    strike: z.boolean().optional(),
    underline: z.enum(['none', 'single', 'double', 'singleAccounting', 'doubleAccounting']).optional(),
    raised: z.enum(['none', 'superscript', 'subscript']).optional(),
    colour: Colour.nullable().optional(),
  }).optional(),
  fill: Fill.optional(),
  borders: Sides.optional(),
  numberFormat: UserText.optional(),
  alignment: record({
    across: z.enum(acrossInFile).optional(),
    down: z.enum(downInFile).optional(),
    wrap: z.boolean().optional(),
    shrink: z.boolean().optional(),
    indent: Amount.optional(),
    turn: Amount.optional(),
  }).optional(),
  locked: z.boolean().optional(),
  hidden: z.boolean().optional(),
})
export type StyleChange = z.infer<typeof StyleChange>

export function whyNotFormat(code: string): Refusal<'invalid'> | undefined {
  const plain = code.replace(/"[^"]*"|\\.|[_*]./g, ''),
    bad = /["\\]|\[[^\]]*$|^[^[]*\]/.exec(plain)
  if (bad !== null) return refuse('invalid', `The number format ${code} has a quote or a bracket that is not closed`)
  const bare = plain.replace(/\[[^\][]*\]/g, '')
  if (bare.split(';').length > 4)
    return refuse('invalid', 'A number format has at most four parts: positive, negative, zero and text')
  if (/^general$/i.test(bare.trim())) return undefined
  const odd = /[A-Za-z]/.exec(bare.replace(/general|am\/pm|a\/p|[ymdhsbeg]|[eE][+-]/gi, ''))
  return odd === null
    ? undefined
    : refuse(
        'invalid',
        `"${odd[0]}" in the number format ${code} means nothing to Excel. Put words in quotes, such as 0.0" x"`,
      )
}
export function changeFrom({ font, fill, borders, numberFormat, alignment, locked, hidden }: StyleInput): StyleChange {
  const lines = borders === undefined ? undefined : { ...sides(borders) }
  return StyleChange.parse({
    ...(font === undefined
      ? {}
      : {
          font: {
            ...font,
            ...(font.colour === undefined || font.colour === null ? {} : { colour: colourOf(font.colour) }),
          },
        }),
    ...(fill === undefined
      ? {}
      : {
          fill:
            fill === null
              ? { pattern: 'none' }
              : typeof fill === 'object' && 'pattern' in fill
                ? {
                    pattern: fill.pattern,
                    ...(fill.colour === undefined ? {} : { colour: colourOf(fill.colour) }),
                    ...(fill.back === undefined ? {} : { back: colourOf(fill.back) }),
                  }
                : { pattern: 'solid', colour: colourOf(fill) },
        }),
    ...(lines === undefined ? {} : { borders: lines }),
    ...(numberFormat === undefined ? {} : { numberFormat: numberFormat ?? 'General' }),
    ...(alignment === undefined
      ? {}
      : {
          alignment: {
            ...alignment,
            ...(alignment.across === undefined ? {} : { across: acrossInFile[alignment.across] }),
            ...(alignment.down === undefined ? {} : { down: downInFile[alignment.down] }),
          },
        }),
    ...(locked === undefined ? {} : { locked }),
    ...(hidden === undefined ? {} : { hidden }),
  })
}
function sides(lines: NonNullable<StyleInput['borders']>): z.infer<typeof Sides> {
  const pick = (...list: readonly (z.infer<typeof LineInput> | undefined)[]): Line | undefined => {
    const found = list.find((x) => x !== undefined)
    return found === undefined ? undefined : lineOf(found)
  }
  return Sides.parse({
    left: pick(lines.left, lines.outline, lines.all),
    right: pick(lines.right, lines.outline, lines.all),
    top: pick(lines.top, lines.outline, lines.all),
    bottom: pick(lines.bottom, lines.outline, lines.all),
    across: pick(lines.inside, lines.all),
    down: pick(lines.inside, lines.all),
    up: pick(lines.diagonalUp),
    falling: pick(lines.diagonalDown),
  })
}
export interface Edges {
  readonly left: boolean
  readonly right: boolean
  readonly top: boolean
  readonly bottom: boolean
}
export function changed(style: CellStyle, change: StyleChange, edges: Edges): CellStyle {
  const { fromFile: _fromFile, ...base } = style,
    { font, fill, borders, alignment, ...plain } = change
  return CellStyle.parse({
    ...base,
    ...without(plain),
    font: font === undefined ? base.font : fontWith(base.font, font),
    fill: fill ?? base.fill,
    borders: borders === undefined ? base.borders : bordersWith(base.borders, borders, edges),
    alignment: { ...base.alignment, ...without(alignment) },
  })
}
function fontWith(font: Font, { colour, ...rest }: NonNullable<StyleChange['font']>): Font {
  const { colour: old, scheme, ...base } = font,
    next = colour === undefined ? old : (colour ?? undefined)
  return Font.parse({
    ...base,
    ...without(rest),
    ...without({ scheme: rest.name === undefined ? scheme : undefined, colour: next }),
  })
}
function bordersWith(
  old: Borders,
  asked: NonNullable<StyleChange['borders']>,
  { left, right, top, bottom }: Edges,
): Borders {
  const next = {
      left: left ? asked.left : asked.down,
      right: right ? asked.right : asked.down,
      top: top ? asked.top : asked.across,
      bottom: bottom ? asked.bottom : asked.across,
    },
    diagonal = asked.up ?? asked.falling,
    kept: Borders = { ...old, ...without(next) }
  const all =
    diagonal === undefined
      ? kept
      : {
          ...kept,
          diagonal,
          up: asked.up === undefined ? old.up : asked.up.kind !== 'none',
          down: asked.falling === undefined ? old.down : asked.falling.kind !== 'none',
        }
  return withoutNone(all)
}
const withoutNone = (borders: Borders): Borders => {
  const line = (l: Line | undefined): Line | undefined => (l === undefined || l.kind === 'none' ? undefined : l),
    { left, right, top, bottom, diagonal, up, down } = borders,
    kept = line(diagonal)
  return {
    ...without({
      left: line(left),
      right: line(right),
      top: line(top),
      bottom: line(bottom),
      diagonal: kept,
      up: kept === undefined || up !== true ? undefined : up,
      down: kept === undefined || down !== true ? undefined : down,
    }),
  }
}
