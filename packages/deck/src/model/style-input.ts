import { z } from 'zod'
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
const share = z.number().min(0).max(1)
export const ColourInput = z
  .union([
    z
      .string()
      .regex(/^#[0-9a-fA-F]{6}$/)
      .describe('A fixed colour, such as #1F3A5F'),
    z.strictObject({
      theme: z.enum(themeColours),
      lighter: share.optional(),
      darker: share.optional(),
      opacity: share.optional(),
    }),
    z.strictObject({ fixed: z.string().regex(/^#[0-9a-fA-F]{6}$/), opacity: share }),
  ])
  .describe(
    'Prefer one of the theme, such as { "theme": "accent1", "lighter": 0.4 }, so that the deck stays on its template',
  )
export type ColourInput = z.infer<typeof ColourInput>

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

const size = z.number().min(1).max(4000)
export const TextStyleInput = z.strictObject({
  font: z
    .string()
    .min(1)
    .max(100)
    .nullable()
    .optional()
    .describe('A font name, or "heading" or "body" for the theme\'s'),
  size: size.nullable().optional(),
  colour: ColourInput.nullable().optional(),
  bold: z.boolean().nullable().optional(),
  italic: z.boolean().nullable().optional(),
  underline: z.boolean().nullable().optional(),
  strike: z.boolean().nullable().optional(),
  raised: z.enum(['super', 'sub']).nullable().optional(),
  highlight: z
    .string()
    .regex(/^#[0-9a-fA-F]{6}$/)
    .nullable()
    .optional(),
  spacing: z.number().min(-100).max(100).nullable().optional(),
  capitals: z.enum(['all', 'small', 'none']).nullable().optional(),
})
export type TextStyleInput = z.infer<typeof TextStyleInput>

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
export const ParagraphStyleInput = z.strictObject({
  align: z.enum(['left', 'centre', 'right', 'justified', 'distributed']).nullable().optional(),
  level: z.int().min(1).max(9).optional(),
  spaceBefore: z.number().min(0).max(1584).nullable().optional(),
  spaceAfter: z.number().min(0).max(1584).nullable().optional(),
  lineSpacing: z
    .union([z.number().min(0.1).max(10), z.strictObject({ points: z.number().min(1).max(1584) })])
    .nullable()
    .optional()
    .describe('1.5 for one and a half lines, or a fixed height in points'),
  bullet: z
    .union([
      z.literal('none'),
      z.strictObject({
        sign: z.string().min(1).max(4),
        font: z.string().max(100).optional(),
        colour: ColourInput.optional(),
      }),
      z.strictObject({
        numbers: z.enum(numberingNames),
        from: z.int().min(1).max(32_767).optional(),
        colour: ColourInput.optional(),
      }),
    ])
    .nullable()
    .optional(),
  indent: z.number().min(0).max(4032).nullable().optional().describe('Where the text begins, in points'),
  hanging: z.number().min(0).max(4032).nullable().optional().describe('How far the first line stands before that'),
  rightToLeft: z.boolean().nullable().optional(),
})
export type ParagraphStyleInput = z.infer<typeof ParagraphStyleInput>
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

const width = z.number().min(0).max(1584)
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
export const LineInput = z.union([
  z.literal('none'),
  z.strictObject({
    colour: ColourInput.optional(),
    width: width.optional(),
    dash: z.enum(['solid', 'dotted', 'dashed', 'dashDot', 'longDash']).optional(),
    start: z.enum(['none', 'arrow', 'open', 'circle', 'diamond', 'stealth']).optional(),
    end: z.enum(['none', 'arrow', 'open', 'circle', 'diamond', 'stealth']).optional(),
  }),
])
export type LineInput = z.infer<typeof LineInput>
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
export const InkInput = z.union([
  ColourInput,
  z.strictObject({ from: ColourInput, to: ColourInput, angle: z.number().min(0).max(360).default(90) }),
])
export const FillInput = z.union([z.literal('none'), InkInput])
export type FillInput = z.infer<typeof FillInput>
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
