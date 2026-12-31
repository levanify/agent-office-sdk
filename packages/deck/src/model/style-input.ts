import { Schema } from 'effect'
import { taking, byDefault } from '@office/core'
import { element, withAttributes, withChild, without, type Element } from '@office/ooxml'
import { order } from './order.data.ts'
import { toUnits } from './ids.ts'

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
export const inFile: ReadonlyMap<string, string> = new Map([
  ['dark1', 'tx1'],
  ['light1', 'bg1'],
  ['dark2', 'tx2'],
  ['light2', 'bg2'],
  ['hyperlink', 'hlink'],
  ['followedHyperlink', 'folHlink'],
])
const share = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1))
export const ColourInput = Schema.Union([
  Schema.String.check(Schema.isPattern(/^#[0-9a-fA-F]{6}$/)).annotate({
    description: 'A fixed colour, such as #1F3A5F',
  }),
  taking({
    theme: Schema.Literals(themeColours),
    lighter: Schema.optional(share),
    darker: Schema.optional(share),
    opacity: Schema.optional(share),
  }),
  taking({ fixed: Schema.String.check(Schema.isPattern(/^#[0-9a-fA-F]{6}$/)), opacity: share }),
]).annotate({ description: 'Prefer theme colours like {"theme":"accent1","lighter":0.4} to follow the deck template.' })
export type ColourInput = typeof ColourInput.Type

const whole = (part: number): string => String(Math.round(part * 100_000))
export function colourElement(colour: ColourInput): Element {
  if (typeof colour === 'string') return element('a:srgbClr', { val: colour.slice(1).toUpperCase() })
  const alpha =
    colour.opacity === undefined || colour.opacity === 1
      ? undefined
      : element('a:alpha', { val: whole(colour.opacity) })
  if ('fixed' in colour) return element('a:srgbClr', { val: colour.fixed.slice(1).toUpperCase() }, [alpha])
  const tint =
    colour.lighter === undefined || colour.lighter === 0
      ? []
      : [element('a:lumMod', { val: whole(1 - colour.lighter) }), element('a:lumOff', { val: whole(colour.lighter) })]
  const shade =
    colour.darker === undefined || colour.darker === 0 ? [] : [element('a:lumMod', { val: whole(1 - colour.darker) })]
  return element('a:schemeClr', { val: inFile.get(colour.theme) ?? colour.theme }, [...tint, ...shade, alpha])
}
export const solidFill = (colour: ColourInput): Element => element('a:solidFill', {}, [colourElement(colour)])

const size = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(4000))
export const TextStyleInput = taking({
  font: Schema.optional(
    Schema.NullOr(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(100))).annotate({
      description: 'A font name, or "heading" or "body" for the theme\'s',
    }),
  ),
  size: Schema.optional(Schema.NullOr(size)),
  colour: Schema.optional(Schema.NullOr(ColourInput)),
  bold: Schema.optional(Schema.NullOr(Schema.Boolean)),
  italic: Schema.optional(Schema.NullOr(Schema.Boolean)),
  underline: Schema.optional(Schema.NullOr(Schema.Boolean)),
  strike: Schema.optional(Schema.NullOr(Schema.Boolean)),
  raised: Schema.optional(Schema.NullOr(Schema.Literals(['super', 'sub']))),
  highlight: Schema.optional(Schema.NullOr(Schema.String.check(Schema.isPattern(/^#[0-9a-fA-F]{6}$/)))),
  spacing: Schema.optional(
    Schema.NullOr(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-100), Schema.isLessThanOrEqualTo(100))),
  ),
  capitals: Schema.optional(Schema.NullOr(Schema.Literals(['all', 'small', 'none']))),
})
export type TextStyleInput = typeof TextStyleInput.Type

const fills: readonly string[] = ['a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill']
const onOff = (value: boolean | null): string | undefined => (value === null ? undefined : value ? '1' : '0')
export function withTextStyle(settings: Element, style: TextStyleInput): Element {
  const changes: Record<string, string | undefined> = {}
  if (style.size !== undefined) changes['sz'] = style.size === null ? undefined : String(Math.round(style.size * 100))
  if (style.bold !== undefined) changes['b'] = onOff(style.bold)
  if (style.italic !== undefined) changes['i'] = onOff(style.italic)
  if (style.underline !== undefined)
    changes['u'] = style.underline === null ? undefined : style.underline ? 'sng' : 'none'
  if (style.strike !== undefined)
    changes['strike'] = style.strike === null ? undefined : style.strike ? 'sngStrike' : 'noStrike'
  if (style.raised !== undefined)
    changes['baseline'] = style.raised === null ? undefined : style.raised === 'super' ? '30000' : '-25000'
  if (style.spacing !== undefined)
    changes['spc'] = style.spacing === null ? undefined : String(Math.round(style.spacing * 100))
  if (style.capitals !== undefined) changes['cap'] = style.capitals ?? undefined
  let next = withAttributes(settings, changes)
  if (style.colour !== undefined) next = without(next, ...fills)
  if (style.colour !== undefined && style.colour !== null)
    next = withChild(next, solidFill(style.colour), order.runSettings)
  if (style.highlight !== undefined)
    next =
      style.highlight === null
        ? without(next, 'a:highlight')
        : withChild(next, element('a:highlight', {}, [colourElement(style.highlight)]), order.runSettings)
  if (style.font !== undefined) next = without(next, 'a:latin', 'a:ea', 'a:cs', 'a:sym')
  if (style.font !== undefined && style.font !== null) {
    const theme = style.font === 'heading' ? '+mj' : style.font === 'body' ? '+mn' : undefined
    for (const [name, ending] of [
      ['a:latin', '-lt'],
      ['a:ea', '-ea'],
      ['a:cs', '-cs'],
    ] as const)
      next = withChild(
        next,
        element(name, { typeface: theme === undefined ? style.font : `${theme}${ending}` }),
        order.runSettings,
      )
  }
  return next
}

export const numberings = {
  arabicPeriod: '1.',
  arabicParenR: '1)',
  alphaLcPeriod: 'a.',
  alphaUcPeriod: 'A.',
  alphaLcParenR: 'a)',
  romanLcPeriod: 'i.',
  romanUcPeriod: 'I.',
} as const
const numberingNames = ['1.', '1)', 'a.', 'A.', 'a)', 'i.', 'I.'] as const
export const ParagraphStyleInput = taking({
  align: Schema.optional(Schema.NullOr(Schema.Literals(['left', 'centre', 'right', 'justified', 'distributed']))),
  level: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(9))),
  spaceBefore: Schema.optional(
    Schema.NullOr(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1584))),
  ),
  spaceAfter: Schema.optional(
    Schema.NullOr(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1584))),
  ),
  lineSpacing: Schema.optional(
    Schema.NullOr(
      Schema.Union([
        Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0.1), Schema.isLessThanOrEqualTo(10)),
        taking({ points: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(1584)) }),
      ]),
    ).annotate({ description: '1.5 for one and a half lines, or a fixed height in points' }),
  ),
  bullet: Schema.optional(
    Schema.NullOr(
      Schema.Union([
        Schema.Literal('none'),
        taking({
          sign: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(4)),
          font: Schema.optional(Schema.String.check(Schema.isMaxLength(100))),
          colour: Schema.optional(ColourInput),
        }),
        taking({
          numbers: Schema.Literals(numberingNames),
          from: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(32_767))),
          colour: Schema.optional(ColourInput),
        }),
      ]),
    ),
  ),
  indent: Schema.optional(
    Schema.NullOr(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(4032))).annotate({
      description: 'Where the text begins, in points',
    }),
  ),
  hanging: Schema.optional(
    Schema.NullOr(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(4032))).annotate({
      description: 'How far the first line stands before that',
    }),
  ),
  rightToLeft: Schema.optional(Schema.NullOr(Schema.Boolean)),
})
export type ParagraphStyleInput = typeof ParagraphStyleInput.Type
export const sides = { left: 'l', centre: 'ctr', right: 'r', justified: 'just', distributed: 'dist' } as const
const spacing = (name: string, points: number): Element =>
  element(name, {}, [element('a:spcPts', { val: Math.round(points * 100) })])

export function withParagraphStyle(settings: Element, style: ParagraphStyleInput): Element {
  const changes: Record<string, string | undefined> = {}
  if (style.align !== undefined) changes['algn'] = style.align === null ? undefined : sides[style.align]
  if (style.level !== undefined) changes['lvl'] = style.level === 1 ? undefined : String(style.level - 1)
  if (style.indent !== undefined) changes['marL'] = style.indent === null ? undefined : String(toUnits(style.indent))
  if (style.hanging !== undefined)
    changes['indent'] = style.hanging === null ? undefined : String(-toUnits(style.hanging))
  if (style.rightToLeft !== undefined) changes['rtl'] = onOff(style.rightToLeft)
  let next = withAttributes(settings, changes)
  const put = (e: Element): void => {
    next = withChild(next, e, order.paragraphSettings)
  }
  if (style.spaceBefore !== undefined) {
    next = without(next, 'a:spcBef')
    if (style.spaceBefore !== null) put(spacing('a:spcBef', style.spaceBefore))
  }
  if (style.spaceAfter !== undefined) {
    next = without(next, 'a:spcAft')
    if (style.spaceAfter !== null) put(spacing('a:spcAft', style.spaceAfter))
  }
  if (style.lineSpacing !== undefined) {
    next = without(next, 'a:lnSpc')
    if (typeof style.lineSpacing === 'number')
      put(element('a:lnSpc', {}, [element('a:spcPct', { val: whole(style.lineSpacing) })]))
    else if (style.lineSpacing !== null) put(spacing('a:lnSpc', style.lineSpacing.points))
  }
  if (style.bullet !== undefined) {
    next = without(
      next,
      'a:buNone',
      'a:buAutoNum',
      'a:buChar',
      'a:buBlip',
      'a:buFont',
      'a:buFontTx',
      'a:buClr',
      'a:buClrTx',
    )
    if (style.bullet === 'none') put(element('a:buNone'))
    else if (style.bullet !== null) {
      if (style.bullet.colour !== undefined) put(element('a:buClr', {}, [colourElement(style.bullet.colour)]))
      if ('sign' in style.bullet) {
        put(element('a:buFont', { typeface: style.bullet.font ?? 'Arial' }))
        put(element('a:buChar', { char: style.bullet.sign }))
      } else {
        const wanted = style.bullet.numbers
        put(element('a:buFont', { typeface: '+mj-lt' }))
        put(
          element('a:buAutoNum', {
            type: Object.entries(numberings).find(([, shown]) => shown === wanted)?.[0] ?? 'arabicPeriod',
            startAt: style.bullet.from,
          }),
        )
      }
    }
  }
  return next
}

const width = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1584))
export const dashes = {
  solid: 'solid',
  dotted: 'sysDot',
  dashed: 'dash',
  dashDot: 'dashDot',
  longDash: 'lgDash',
} as const
export const arrows = {
  none: 'none',
  arrow: 'triangle',
  open: 'arrow',
  circle: 'oval',
  diamond: 'diamond',
  stealth: 'stealth',
} as const
export const LineInput = Schema.Union([
  Schema.Literal('none'),
  taking({
    colour: Schema.optional(ColourInput),
    width: Schema.optional(width),
    dash: Schema.optional(Schema.Literals(['solid', 'dotted', 'dashed', 'dashDot', 'longDash'])),
    start: Schema.optional(Schema.Literals(['none', 'arrow', 'open', 'circle', 'diamond', 'stealth'])),
    end: Schema.optional(Schema.Literals(['none', 'arrow', 'open', 'circle', 'diamond', 'stealth'])),
  }),
])
export type LineInput = typeof LineInput.Type
export function withLine(before: Element | undefined, line: LineInput, name = 'a:ln'): Element {
  const now = before ?? element(name)
  if (line === 'none')
    return withChild(without(now, ...fills, 'a:prstDash', 'a:custDash'), element('a:noFill'), order.line)
  let next = line.width === undefined ? now : withAttributes(now, { w: toUnits(line.width) })
  if (line.colour !== undefined) next = withChild(without(next, ...fills), solidFill(line.colour), order.line)
  if (line.dash !== undefined)
    next = withChild(without(next, 'a:custDash'), element('a:prstDash', { val: dashes[line.dash] }), order.line)
  if (line.start !== undefined) next = withChild(next, element('a:headEnd', { type: arrows[line.start] }), order.line)
  if (line.end !== undefined) next = withChild(next, element('a:tailEnd', { type: arrows[line.end] }), order.line)
  return next
}
export const InkInput = Schema.Union([
  ColourInput,
  taking({
    from: ColourInput,
    to: ColourInput,
    angle: byDefault(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(360)), 90),
  }),
])
export const FillInput = Schema.Union([Schema.Literal('none'), InkInput])
export type FillInput = typeof FillInput.Type
export function fillElement(fill: FillInput): Element {
  if (fill === 'none') return element('a:noFill')
  if (typeof fill === 'string' || !('from' in fill)) return solidFill(fill)
  const stop = (at: number, colour: ColourInput): Element => element('a:gs', { pos: at }, [colourElement(colour)])
  return element('a:gradFill', { rotWithShape: '1' }, [
    element('a:gsLst', {}, [stop(0, fill.from), stop(100_000, fill.to)]),
    element('a:lin', { ang: Math.round(fill.angle * 60_000), scaled: '0' }),
  ])
}
export const withFill = (parent: Element, fill: FillInput, sequence: readonly string[]): Element =>
  withChild(without(parent, ...fills), fillElement(fill), sequence)
