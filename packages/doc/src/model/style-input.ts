import { element, withAttributes, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import { taking } from '@office/core'
import { colourIn, highlightColour, highlightNames, type Theme } from './theme.ts'
import { child } from '@office/ooxml'
import { sameTabPosition } from './paragraph-format.ts'
import { language } from './proof-language.ts'
import { drop, put, setOrDrop, setting, twips, wholeOf } from './tree.ts'

export const themeColours = [
  'dark1',
  'light1',
  'dark2',
  'light2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hyperlink',
  'followedHyperlink',
] as const
const inFile: ReadonlyMap<string, string> = new Map([
  ['dark1', 'text1'],
  ['light1', 'background1'],
  ['dark2', 'text2'],
  ['light2', 'background2'],
])
const share = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1)),
  fixed = Schema.String.check(Schema.isPattern(/^#[0-9a-fA-F]{6}$/))
export const ColourInput = Schema.Union([
  fixed.annotate({ description: 'A fixed colour, such as #1F3A5F' }),
  taking({ theme: Schema.Literals(themeColours), lighter: Schema.optional(share), darker: Schema.optional(share) }),
]).annotate({
  description:
    'Prefer one of the theme, such as { "theme": "accent1", "lighter": 0.4 }, so that the document stays on its template',
})
export type ColourInput = typeof ColourInput.Type
const wholePart = (value: number): number => Math.round((1 - value) * 255)
const part = (value: number): string => wholePart(value).toString(16).padStart(2, '0').toUpperCase()
export type ColourSlot = 'text' | 'fill' | 'border'
export function colourAttributes(
  theme: Theme,
  colour: ColourInput,
  slot: ColourSlot,
): Readonly<Record<string, string | undefined>> {
  const names =
    slot === 'fill'
      ? { value: 'w:fill', theme: 'w:themeFill', tint: 'w:themeFillTint', shade: 'w:themeFillShade' }
      : {
          value: slot === 'text' ? 'w:val' : 'w:color',
          theme: 'w:themeColor',
          tint: 'w:themeTint',
          shade: 'w:themeShade',
        }
  if (typeof colour === 'string')
    return {
      [names.value]: colour.slice(1).toUpperCase(),
      [names.theme]: undefined,
      [names.tint]: undefined,
      [names.shade]: undefined,
    }
  const named = {
    [names.theme]: inFile.get(colour.theme) ?? colour.theme,
    [names.tint]: colour.lighter === undefined || colour.lighter === 0 ? undefined : part(colour.lighter),
    [names.shade]: colour.darker === undefined || colour.darker === 0 ? undefined : part(colour.darker),
  }
  return {
    [names.value]: (colourIn(theme, element(slot === 'text' ? 'w:color' : 'x', named), slot) ?? '#000000').slice(1),
    ...named,
  }
}
export const shading = (theme: Theme, colour: ColourInput): Element =>
  element('w:shd', { 'w:val': 'clear', 'w:color': 'auto', ...colourAttributes(theme, colour, 'fill') })

export const TextStyleInput = taking({
  language: Schema.optional(
    Schema.NullOr(Schema.String.check(Schema.isPattern(language))).annotate({
      description: 'Primary proofing language, such as fr-FR. Use null to inherit it',
    }),
  ),
  font: Schema.optional(
    Schema.NullOr(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(100))).annotate({
      description: 'A font name, or "heading" or "body" for the theme\'s',
    }),
  ),
  size: Schema.optional(
    Schema.NullOr(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(1638))),
  ),
  colour: Schema.optional(Schema.NullOr(ColourInput)),
  bold: Schema.optional(Schema.NullOr(Schema.Boolean)),
  italic: Schema.optional(Schema.NullOr(Schema.Boolean)),
  underline: Schema.optional(Schema.NullOr(Schema.Boolean)),
  strike: Schema.optional(Schema.NullOr(Schema.Boolean)),
  raised: Schema.optional(Schema.NullOr(Schema.Literals(['super', 'sub']))),
  highlight: Schema.optional(Schema.NullOr(fixed)),
  spacing: Schema.optional(
    Schema.NullOr(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-100), Schema.isLessThanOrEqualTo(100))),
  ),
  capitals: Schema.optional(Schema.NullOr(Schema.Literals(['all', 'small', 'none']))),
}).annotate({ description: 'null takes a setting away, so that the style decides again' })
export type TextStyleInput = typeof TextStyleInput.Type
export const plainText: Readonly<TextStyleInput> = {
  font: null,
  size: null,
  colour: null,
  bold: null,
  italic: null,
  underline: null,
  strike: null,
  raised: null,
  highlight: null,
  spacing: null,
  capitals: null,
}

const fontsFor = (font: string): Element => {
  const theme = font === 'heading' ? 'major' : font === 'body' ? 'minor' : undefined
  return theme === undefined
    ? element('w:rFonts', { 'w:ascii': font, 'w:hAnsi': font, 'w:eastAsia': font, 'w:cs': font })
    : element('w:rFonts', {
        'w:asciiTheme': `${theme}HAnsi`,
        'w:hAnsiTheme': `${theme}HAnsi`,
        'w:eastAsiaTheme': `${theme}EastAsia`,
        'w:cstheme': `${theme}Bidi`,
      })
}
export function withTextStyle(
  settings: Element,
  style: TextStyleInput,
  theme: Theme,
  of: 'words' | 'named style' = 'words',
): Element {
  let next = settings
  const both = (names: readonly string[], value: string | number | boolean | null | undefined): void => {
    for (const name of names) next = setOrDrop(next, name, value)
  }
  if (style.language !== undefined) next = merged(next, 'w:lang', { 'w:val': style.language ?? undefined })
  if (style.font !== undefined) next = style.font === null ? drop(next, 'w:rFonts') : put(next, fontsFor(style.font))
  both(['w:b', 'w:bCs'], style.bold)
  both(['w:i', 'w:iCs'], style.italic)
  both(['w:sz', 'w:szCs'], typeof style.size === 'number' ? Math.round(style.size * 2) : style.size)
  both(['w:strike'], style.strike)
  if (style.strike !== undefined) next = drop(next, 'w:dstrike')
  both(['w:u'], typeof style.underline === 'boolean' ? (style.underline ? 'single' : 'none') : style.underline)
  both(['w:vertAlign'], style.raised === 'super' ? 'superscript' : style.raised === 'sub' ? 'subscript' : style.raised)
  both(['w:spacing'], typeof style.spacing === 'number' ? twips(style.spacing) : style.spacing)
  if (style.capitals !== undefined) {
    next = drop(next, 'w:caps', 'w:smallCaps')
    if (style.capitals === 'none') next = put(put(next, setting('w:caps', false)), setting('w:smallCaps', false))
    else if (style.capitals !== null)
      next = put(next, setting(style.capitals === 'all' ? 'w:caps' : 'w:smallCaps', true))
  }
  if (style.colour !== undefined)
    next =
      style.colour === null
        ? drop(next, 'w:color')
        : put(next, element('w:color', colourAttributes(theme, style.colour, 'text')))
  if (style.highlight !== undefined) {
    const wanted = style.highlight?.toUpperCase(),
      named = highlightNames.find((n) => highlightColour(n) === wanted)
    next = drop(next, 'w:highlight', 'w:shd')
    if (named !== undefined && of === 'words') next = put(next, setting('w:highlight', named))
    else if (wanted !== undefined) next = put(next, shading(theme, wanted))
  }
  return next
}

const points = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1584)),
  alignments = { left: 'left', centre: 'center', right: 'right', justified: 'both', distributed: 'distribute' } as const
export const numberings = ['1.', '1)', 'a.', 'A.', 'a)', 'i.', 'I.', '1.1.1'] as const
export const BulletInput = Schema.Union([
  Schema.Literal('none'),
  Schema.Literal('bullet').annotate({ description: 'The usual bullet' }),
  taking({
    sign: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(4)),
    font: Schema.optional(Schema.String.check(Schema.isMaxLength(100))),
    colour: Schema.optional(ColourInput),
  }),
  taking({
    numbers: Schema.Literals(numberings),
    from: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(32_767))),
    colour: Schema.optional(ColourInput),
  }),
])
export type BulletInput = typeof BulletInput.Type
export const LineInput = Schema.Union([
  Schema.Literal('none'),
  taking({
    colour: Schema.optional(ColourInput),
    width: Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0.25), Schema.isLessThanOrEqualTo(12))),
    dash: Schema.optional(Schema.Literals(['solid', 'double', 'dotted', 'dashed'])),
  }),
])
export type LineInput = typeof LineInput.Type
const Tab = Schema.Union([
  taking({
    at: points,
    align: Schema.Literals(['left', 'center', 'right', 'decimal']),
    leader: Schema.optional(Schema.Literals(['dot', 'hyphen', 'underscore', 'heavy', 'middleDot'])),
  }),
  taking({ at: points, align: Schema.Literal('bar') }),
  taking({ at: points, align: Schema.Literal('clear') }),
])
const Tabs = Schema.Array(Tab).check(
  Schema.isMaxLength(64),
  Schema.makeFilter(
    (tabs) => {
      const positions = tabs.map((tab) => twips(tab.at) / 20).sort((a, b) => a - b)
      return positions.every((at, i) => i === 0 || !sameTabPosition(at, positions[i - 1] ?? at))
    },
    { message: 'Choose distinct tab stops at least 0.6 points apart' },
  ),
)
export const ParagraphStyleInput = taking({
  tabs: Schema.optional(
    Schema.NullOr(Tabs).annotate({
      description:
        'Replace direct tab stops in points from the column edge. A bar draws a rule. A clear removes an inherited stop. Use null to inherit all stops',
    }),
  ),
  align: Schema.optional(Schema.NullOr(Schema.Literals(['left', 'centre', 'right', 'justified', 'distributed']))),
  level: Schema.optional(
    Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(9)).annotate({
      description: 'How deep in its list, from 1',
    }),
  ),
  spaceBefore: Schema.optional(Schema.NullOr(points)),
  spaceAfter: Schema.optional(Schema.NullOr(points)),
  lineSpacing: Schema.optional(
    Schema.NullOr(
      Schema.Union([
        Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0.1), Schema.isLessThanOrEqualTo(10)),
        taking({ points: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(1584)) }),
      ]),
    ).annotate({ description: '1.5 for one and a half lines, or a fixed height in points' }),
  ),
  bullet: Schema.optional(Schema.NullOr(BulletInput)),
  indent: Schema.optional(Schema.NullOr(points).annotate({ description: 'Where the text begins, in points' })),
  hanging: Schema.optional(
    Schema.NullOr(points).annotate({ description: 'How far the first line stands before that' }),
  ),
  firstLine: Schema.optional(
    Schema.NullOr(points).annotate({ description: 'How far the first line stands after that' }),
  ),
  rightToLeft: Schema.optional(Schema.NullOr(Schema.Boolean)),
  widowControl: Schema.optional(
    Schema.NullOr(Schema.Boolean).annotate({
      description: 'Keep the first two and last two lines together across a page or column break',
    }),
  ),
  keepWithNext: Schema.optional(Schema.NullOr(Schema.Boolean)),
  keepLinesTogether: Schema.optional(Schema.NullOr(Schema.Boolean)),
  startOnNewPage: Schema.optional(Schema.NullOr(Schema.Boolean)),
  lineLeft: Schema.optional(Schema.NullOr(LineInput)),
  lineRight: Schema.optional(Schema.NullOr(LineInput)),
  lineBetween: Schema.optional(Schema.NullOr(LineInput)),
  fill: Schema.optional(Schema.NullOr(ColourInput)),
  lineBelow: Schema.optional(Schema.NullOr(LineInput)),
  lineAbove: Schema.optional(Schema.NullOr(LineInput)),
})
export type ParagraphStyleInput = typeof ParagraphStyleInput.Type

const merged = (
  settings: Element,
  name: string,
  changes: Readonly<Record<string, string | number | undefined>>,
): Element => {
  const next = withAttributes(child(settings, name) ?? element(name), changes)
  return Object.keys(next.attributes).length === 0 ? drop(settings, name) : put(settings, next)
}
const wide = (value: number | null): number | undefined => (value === null ? undefined : twips(value))
const dashes = { solid: 'single', double: 'double', dotted: 'dotted', dashed: 'dashed' } as const
export const lineElement = (name: string, line: LineInput, theme: Theme, space?: number): Element =>
  line === 'none'
    ? element(name, { 'w:val': 'nil', 'w:space': space })
    : element(name, {
        'w:val': dashes[line.dash ?? 'solid'],
        'w:sz': Math.round((line.width ?? 0.5) * 8),
        'w:space': space ?? 0,
        ...(line.colour === undefined ? { 'w:color': 'auto' } : colourAttributes(theme, line.colour, 'border')),
      })

export function withParagraphStyle(settings: Element, style: ParagraphStyleInput, theme: Theme): Element {
  let next = setOrDrop(settings, 'w:jc', typeof style.align === 'string' ? alignments[style.align] : style.align)
  next = setOrDrop(
    setOrDrop(
      setOrDrop(setOrDrop(next, 'w:bidi', style.rightToLeft), 'w:keepNext', style.keepWithNext),
      'w:keepLines',
      style.keepLinesTogether,
    ),
    'w:pageBreakBefore',
    style.startOnNewPage,
  )
  next = setOrDrop(next, 'w:widowControl', style.widowControl)
  if (style.tabs !== undefined) {
    const tabs = style.tabs?.toSorted((a, b) => a.at - b.at) ?? []
    next =
      tabs.length === 0
        ? drop(next, 'w:tabs')
        : put(
            next,
            element(
              'w:tabs',
              {},
              tabs.map((tab) =>
                element('w:tab', {
                  'w:val': tab.align,
                  'w:pos': twips(tab.at),
                  'w:leader': 'leader' in tab ? tab.leader : undefined,
                }),
              ),
            ),
          )
  }
  if (style.spaceBefore !== undefined)
    next = merged(next, 'w:spacing', {
      'w:before': wide(style.spaceBefore),
      'w:beforeLines': undefined,
      'w:beforeAutospacing': undefined,
    })
  if (style.spaceAfter !== undefined)
    next = merged(next, 'w:spacing', {
      'w:after': wide(style.spaceAfter),
      'w:afterLines': undefined,
      'w:afterAutospacing': undefined,
    })
  if (style.lineSpacing !== undefined) {
    const { lineSpacing } = style
    next = merged(
      next,
      'w:spacing',
      lineSpacing === null
        ? { 'w:line': undefined, 'w:lineRule': undefined }
        : typeof lineSpacing === 'number'
          ? { 'w:line': Math.round(lineSpacing * 240), 'w:lineRule': 'auto' }
          : { 'w:line': twips(lineSpacing.points), 'w:lineRule': 'exact' },
    )
  }
  if (style.indent !== undefined)
    next = merged(next, 'w:ind', {
      'w:left': wide(style.indent),
      'w:leftChars': undefined,
      'w:start': undefined,
      'w:startChars': undefined,
    })
  if (style.hanging !== undefined || style.firstLine !== undefined) {
    const hanging = typeof style.firstLine === 'number' ? null : style.hanging
    const first = typeof hanging === 'number' ? null : style.firstLine
    next = merged(next, 'w:ind', {
      ...(hanging === undefined ? {} : { 'w:hanging': wide(hanging), 'w:hangingChars': undefined }),
      ...(first === undefined ? {} : { 'w:firstLine': wide(first), 'w:firstLineChars': undefined }),
    })
  }
  if (style.fill !== undefined) next = style.fill === null ? drop(next, 'w:shd') : put(next, shading(theme, style.fill))
  for (const [name, line] of [
    ['w:top', style.lineAbove],
    ['w:left', style.lineLeft],
    ['w:bottom', style.lineBelow],
    ['w:right', style.lineRight],
    ['w:between', style.lineBetween],
  ] as const) {
    if (line === undefined) continue
    const before = child(next, 'w:pBdr') ?? element('w:pBdr')
    const alias = name === 'w:left' ? 'w:start' : name === 'w:right' ? 'w:end' : undefined
    const edges = alias === undefined ? before : drop(before, alias)
    const side = alias === undefined ? undefined : (child(before, alias) ?? child(before, name))
    const space = line === 'none' ? wholeOf(side?.attributes['w:space']) : 4
    const borders = line === null ? drop(edges, name) : put(edges, lineElement(name, line, theme, space))
    next = borders.children.length === 0 ? drop(next, 'w:pBdr') : put(next, borders)
  }
  return next
}
