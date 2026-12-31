import { taking, record, refuse, UserText, Amount, type Refusal, ownData } from '@office/core'
import { Schema, Struct } from 'effect'
import { acrossInFile, acrossKinds, downInFile, downKinds } from '../model/alignment-words.ts'
import { CellStyle, Colour, Fill, FixedColour, Font, Line, lineKinds, patterns, type Borders } from '../model/style.ts'
import { amount, without } from './lasting.ts'
const readFont = ownData(Font)
const readCellStyle = ownData(CellStyle)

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
const share = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1)),
  fixed = Schema.String.check(Schema.isPattern(/^#[0-9A-Fa-f]{6}$/))
export const ColourInput = Schema.Union([
  fixed.annotate({ description: 'A fixed colour, such as #1F4E79' }),
  taking({ theme: Schema.Literals(themeNames), lighter: Schema.optional(share), darker: Schema.optional(share) }),
]).annotate({ description: 'Prefer one of the theme, such as {"theme":"accent1","lighter":0.4}' })
export type ColourInput = typeof ColourInput.Type
export function colourOf(asked: ColourInput): Colour {
  if (typeof asked === 'string') return { rgb: FixedColour.make(asked.toUpperCase()) }
  const tint = asked.lighter ?? -(asked.darker ?? 0)
  return { theme: amount(themeNames.indexOf(asked.theme)), ...(tint === 0 ? {} : { tint: amount(tint) }) }
}
export const LineInput = Schema.NullOr(
  Schema.Union([
    Schema.Literals(lineKinds),
    taking({ kind: Schema.Literals(lineKinds), colour: Schema.optional(ColourInput) }),
  ]),
).annotate({ description: 'A line such as thin, or {"kind":"thin","colour":{"theme":"accent1"}}. null removes it' })
const lineOf = (line: typeof LineInput.Type): Line =>
  line === null
    ? { kind: 'none' }
    : typeof line === 'string'
      ? { kind: line, ...(line === 'none' ? {} : { colour: { auto: true } as const }) }
      : { kind: line.kind, colour: line.colour === undefined ? { auto: true } : colourOf(line.colour) }

export const StyleInput = taking({
  font: Schema.optional(
    taking(
      Struct.map(
        taking({
          name: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(31)),
          size: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(409)),
          bold: Schema.Boolean,
          italic: Schema.Boolean,
          strike: Schema.Boolean,
          underline: Schema.Literals(['none', 'single', 'double', 'singleAccounting', 'doubleAccounting']),
          raised: Schema.Literals(['none', 'superscript', 'subscript']),
          colour: Schema.NullOr(ColourInput),
        }).fields,
        Schema.optional,
      ),
    ),
  ),
  fill: Schema.optional(
    Schema.NullOr(
      Schema.Union([
        ColourInput,
        taking({
          pattern: Schema.Literals(patterns),
          colour: Schema.optional(ColourInput),
          back: Schema.optional(ColourInput),
        }),
      ]),
    ),
  ).annotate({ description: 'The colour behind the cells. null removes it' }),
  borders: Schema.optional(
    taking(
      Struct.map(
        taking({
          all: LineInput,
          outline: LineInput,
          inside: LineInput,
          left: LineInput,
          right: LineInput,
          top: LineInput,
          bottom: LineInput,
          diagonalUp: LineInput,
          diagonalDown: LineInput,
        }).fields,
        Schema.optional,
      ),
    ),
  ),
  numberFormat: Schema.optional(Schema.NullOr(Schema.String.check(Schema.isMaxLength(255)))).annotate({
    description: 'An Excel number format, such as #,##0.0 or 0.0%. null gives General',
  }),
  alignment: Schema.optional(
    taking(
      Struct.map(
        taking({
          across: Schema.Literals(acrossKinds),
          down: Schema.Literals(downKinds),
          wrap: Schema.Boolean,
          shrink: Schema.Boolean,
          indent: Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(250)),
          turn: Schema.Int.check(
            Schema.isGreaterThanOrEqualTo(0),
            Schema.isLessThanOrEqualTo(255),
            Schema.makeFilter((turn) => turn <= 180 || turn === 255, {
              message: 'Turn text by 0 to 180, or give 255 to stack the letters',
            }),
          ).annotate({ description: 'Degrees up to 90. 91 to 180 turn down, and 255 stacks the letters' }),
        }).fields,
        Schema.optional,
      ),
    ),
  ),
  locked: Schema.optional(Schema.Boolean).annotate({ description: 'Only matters on a protected sheet' }),
  hidden: Schema.optional(Schema.Boolean).annotate({ description: 'Hides the formula on a protected sheet' }),
})
export type StyleInput = typeof StyleInput.Type
const Sides = record({
  left: Schema.optional(Line),
  right: Schema.optional(Line),
  top: Schema.optional(Line),
  bottom: Schema.optional(Line),
  across: Schema.optional(Line),
  down: Schema.optional(Line),
  up: Schema.optional(Line),
  falling: Schema.optional(Line),
})
const readSides = ownData(Sides)
export const StyleChange = record({
  font: Schema.optional(
    record({
      name: Schema.optional(UserText),
      size: Schema.optional(Amount),
      bold: Schema.optional(Schema.Boolean),
      italic: Schema.optional(Schema.Boolean),
      strike: Schema.optional(Schema.Boolean),
      underline: Schema.optional(Schema.Literals(['none', 'single', 'double', 'singleAccounting', 'doubleAccounting'])),
      raised: Schema.optional(Schema.Literals(['none', 'superscript', 'subscript'])),
      colour: Schema.optional(Schema.NullOr(Colour)),
    }),
  ),
  fill: Schema.optional(Fill),
  borders: Schema.optional(Sides),
  numberFormat: Schema.optional(UserText),
  alignment: Schema.optional(
    record({
      across: Schema.optional(Schema.Literals(Object.values(acrossInFile))),
      down: Schema.optional(Schema.Literals(Object.values(downInFile))),
      wrap: Schema.optional(Schema.Boolean),
      shrink: Schema.optional(Schema.Boolean),
      indent: Schema.optional(Amount),
      turn: Schema.optional(Amount),
    }),
  ),
  locked: Schema.optional(Schema.Boolean),
  hidden: Schema.optional(Schema.Boolean),
})
const readStyleChange = ownData(StyleChange)
export type StyleChange = typeof StyleChange.Type

export const formatForExcel = (code: string): string =>
  code.replace(/"[^"]*"|\\.|[_*].|\[[^\][]*\]|x+/gis, (part) => (/^x+$/i.test(part) ? `"${part}"` : part))
export function whyNotFormat(code: string): Refusal<'invalid'> | undefined {
  const plain = formatForExcel(code).replace(/"[^"]*"|\\.|[_*]./gs, ''),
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
  return readStyleChange({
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
    ...(numberFormat === undefined ? {} : { numberFormat: formatForExcel(numberFormat ?? 'General') }),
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
function sides(lines: NonNullable<StyleInput['borders']>): typeof Sides.Type {
  const pick = (...list: readonly (typeof LineInput.Type | undefined)[]): Line | undefined => {
    const found = list.find((x) => x !== undefined)
    return found === undefined ? undefined : lineOf(found)
  }
  return readSides({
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
  return readCellStyle({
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
  return readFont({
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
