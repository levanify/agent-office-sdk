import { element, withAttributes, type Element } from '@office/ooxml'
import { z } from 'zod'
import { colourIn, highlightColour, highlightNames, type Theme } from './theme.ts'
import { child } from '@office/ooxml'
import { sameTabPosition } from './paragraph-format.ts'
import { language } from './proof-language.ts'
import { drop, put, setOrDrop, setting, twips, wholeOf } from './tree.ts'

export const themeColours = ['dark1', 'light1', 'dark2', 'light2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hyperlink', 'followedHyperlink'] as const
const inFile: ReadonlyMap<string, string> = new Map([['dark1', 'text1'], ['light1', 'background1'], ['dark2', 'text2'], ['light2', 'background2']])
const share = z.number().min(0).max(1), fixed = z.string().regex(/^#[0-9a-fA-F]{6}$/)
export const ColourInput = z.union([fixed.describe('A fixed colour, such as #1F3A5F'), z.strictObject({ theme: z.enum(themeColours), lighter: share.optional(), darker: share.optional() })])
  .describe('Prefer one of the theme, such as { "theme": "accent1", "lighter": 0.4 }, so that the document stays on its template')
export type ColourInput = z.infer<typeof ColourInput>
const wholePart = (value: number): number => Math.round((1 - value) * 255)
const part = (value: number): string => wholePart(value).toString(16).padStart(2, '0').toUpperCase()
export type ColourSlot = 'text' | 'fill' | 'border'
export function colourAttributes(theme: Theme, colour: ColourInput, slot: ColourSlot): Readonly<Record<string, string | undefined>> {
  const names = slot === 'fill' ? { value: 'w:fill', theme: 'w:themeFill', tint: 'w:themeFillTint', shade: 'w:themeFillShade' } : { value: slot === 'text' ? 'w:val' : 'w:color', theme: 'w:themeColor', tint: 'w:themeTint', shade: 'w:themeShade' }
  if (typeof colour === 'string') return { [names.value]: colour.slice(1).toUpperCase(), [names.theme]: undefined, [names.tint]: undefined, [names.shade]: undefined }
  const named = { [names.theme]: inFile.get(colour.theme) ?? colour.theme, [names.tint]: colour.lighter === undefined || colour.lighter === 0 ? undefined : part(colour.lighter), [names.shade]: colour.darker === undefined || colour.darker === 0 ? undefined : part(colour.darker) }
  return { [names.value]: (colourIn(theme, element(slot === 'text' ? 'w:color' : 'x', named), slot) ?? '#000000').slice(1), ...named }
}
export const shading = (theme: Theme, colour: ColourInput): Element => element('w:shd', { 'w:val': 'clear', 'w:color': 'auto', ...colourAttributes(theme, colour, 'fill') })

export const TextStyleInput = z.strictObject({
  language: z.string().regex(language).nullable().optional().describe('Primary proofing language, such as fr-FR. Use null to inherit it'),
  font: z.string().min(1).max(100).nullable().optional().describe('A font name, or "heading" or "body" for the theme\'s'),
  size: z.number().min(1).max(1638).nullable().optional(), colour: ColourInput.nullable().optional(), bold: z.boolean().nullable().optional(), italic: z.boolean().nullable().optional(),
  underline: z.boolean().nullable().optional(), strike: z.boolean().nullable().optional(), raised: z.enum(['super', 'sub']).nullable().optional(),
  highlight: fixed.nullable().optional(), spacing: z.number().min(-100).max(100).nullable().optional(), capitals: z.enum(['all', 'small', 'none']).nullable().optional(),
}).describe('null takes a setting away, so that the style decides again')
export type TextStyleInput = z.infer<typeof TextStyleInput>
export const plainText: Readonly<TextStyleInput> = { font: null, size: null, colour: null, bold: null, italic: null, underline: null, strike: null, raised: null, highlight: null, spacing: null, capitals: null }

const fontsFor = (font: string): Element => {
  const theme = font === 'heading' ? 'major' : font === 'body' ? 'minor' : undefined
  return theme === undefined ? element('w:rFonts', { 'w:ascii': font, 'w:hAnsi': font, 'w:eastAsia': font, 'w:cs': font }) : element('w:rFonts', { 'w:asciiTheme': `${theme}HAnsi`, 'w:hAnsiTheme': `${theme}HAnsi`, 'w:eastAsiaTheme': `${theme}EastAsia`, 'w:cstheme': `${theme}Bidi` })
}
export function withTextStyle(settings: Element, style: TextStyleInput, theme: Theme, of: 'words' | 'named style' = 'words'): Element {
  let next = settings
  const both = (names: readonly string[], value: string | number | boolean | null | undefined): void => { for (const name of names) next = setOrDrop(next, name, value) }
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
    else if (style.capitals !== null) next = put(next, setting(style.capitals === 'all' ? 'w:caps' : 'w:smallCaps', true))
  }
  if (style.colour !== undefined) next = style.colour === null ? drop(next, 'w:color') : put(next, element('w:color', colourAttributes(theme, style.colour, 'text')))
  if (style.highlight !== undefined) {
    const wanted = style.highlight?.toUpperCase(), named = highlightNames.find((n) => highlightColour(n) === wanted)
    next = drop(next, 'w:highlight', 'w:shd')
    if (named !== undefined && of === 'words') next = put(next, setting('w:highlight', named))
    else if (wanted !== undefined) next = put(next, shading(theme, wanted))
  }
  return next
}

const points = z.number().min(0).max(1584), alignments = { left: 'left', centre: 'center', right: 'right', justified: 'both', distributed: 'distribute' } as const
export const numberings = ['1.', '1)', 'a.', 'A.', 'a)', 'i.', 'I.', '1.1.1'] as const
export const BulletInput = z.union([
  z.literal('none'), z.literal('bullet').describe('The usual bullet'), z.strictObject({ sign: z.string().min(1).max(4), font: z.string().max(100).optional(), colour: ColourInput.optional() }),
  z.strictObject({ numbers: z.enum(numberings), from: z.int().min(0).max(32_767).optional(), colour: ColourInput.optional() }),
])
export type BulletInput = z.infer<typeof BulletInput>
export const LineInput = z.union([z.literal('none'), z.strictObject({ colour: ColourInput.optional(), width: z.number().min(0.25).max(12).optional(), dash: z.enum(['solid', 'double', 'dotted', 'dashed']).optional() })])
export type LineInput = z.infer<typeof LineInput>
const Tab = z.union([
  z.strictObject({ at: points, align: z.enum(['left', 'center', 'right', 'decimal']), leader: z.enum(['dot', 'hyphen', 'underscore', 'heavy', 'middleDot']).optional() }),
  z.strictObject({ at: points, align: z.literal('bar') }),
  z.strictObject({ at: points, align: z.literal('clear') }),
])
const Tabs = z.array(Tab).max(64).refine((tabs) => {
  const positions = tabs.map((tab) => twips(tab.at) / 20).sort((a, b) => a - b)
  return positions.every((at, i) => i === 0 || !sameTabPosition(at, positions[i - 1] ?? at))
}, 'Choose distinct tab stops at least 0.6 points apart')
export const ParagraphStyleInput = z.strictObject({
  tabs: Tabs.nullable().optional().describe('Replace direct tab stops in points from the column edge. A bar draws a rule. A clear removes an inherited stop. Use null to inherit all stops'),
  align: z.enum(['left', 'centre', 'right', 'justified', 'distributed']).nullable().optional(), level: z.int().min(1).max(9).optional().describe('How deep in its list, from 1'),
  spaceBefore: points.nullable().optional(), spaceAfter: points.nullable().optional(),
  lineSpacing: z.union([z.number().min(0.1).max(10), z.strictObject({ points: z.number().min(1).max(1584) })]).nullable().optional().describe('1.5 for one and a half lines, or a fixed height in points'),
  bullet: BulletInput.nullable().optional(), indent: points.nullable().optional().describe('Where the text begins, in points'), hanging: points.nullable().optional().describe('How far the first line stands before that'),
  firstLine: points.nullable().optional().describe('How far the first line stands after that'), rightToLeft: z.boolean().nullable().optional(),
  widowControl: z.boolean().nullable().optional().describe('Keep the first two and last two lines together across a page or column break'),
  keepWithNext: z.boolean().nullable().optional(), keepLinesTogether: z.boolean().nullable().optional(), startOnNewPage: z.boolean().nullable().optional(),
  lineLeft: LineInput.nullable().optional(), lineRight: LineInput.nullable().optional(), lineBetween: LineInput.nullable().optional(),
  fill: ColourInput.nullable().optional(), lineBelow: LineInput.nullable().optional(), lineAbove: LineInput.nullable().optional(),
})
export type ParagraphStyleInput = z.infer<typeof ParagraphStyleInput>

const merged = (settings: Element, name: string, changes: Readonly<Record<string, string | number | undefined>>): Element => {
  const next = withAttributes(child(settings, name) ?? element(name), changes)
  return Object.keys(next.attributes).length === 0 ? drop(settings, name) : put(settings, next)
}
const wide = (value: number | null): number | undefined => (value === null ? undefined : twips(value))
const dashes = { solid: 'single', double: 'double', dotted: 'dotted', dashed: 'dashed' } as const
export const lineElement = (name: string, line: LineInput, theme: Theme, space?: number): Element =>
  line === 'none' ? element(name, { 'w:val': 'nil', 'w:space': space }) : element(name, { 'w:val': dashes[line.dash ?? 'solid'], 'w:sz': Math.round((line.width ?? 0.5) * 8), 'w:space': space ?? 0, ...(line.colour === undefined ? { 'w:color': 'auto' } : colourAttributes(theme, line.colour, 'border')) })

export function withParagraphStyle(settings: Element, style: ParagraphStyleInput, theme: Theme): Element {
  let next = setOrDrop(settings, 'w:jc', typeof style.align === 'string' ? alignments[style.align] : style.align)
  next = setOrDrop(setOrDrop(setOrDrop(setOrDrop(next, 'w:bidi', style.rightToLeft), 'w:keepNext', style.keepWithNext), 'w:keepLines', style.keepLinesTogether), 'w:pageBreakBefore', style.startOnNewPage)
  next = setOrDrop(next, 'w:widowControl', style.widowControl)
  if (style.tabs !== undefined) {
    const tabs = style.tabs?.toSorted((a, b) => a.at - b.at) ?? []
    next = tabs.length === 0 ? drop(next, 'w:tabs') : put(next, element('w:tabs', {}, tabs.map((tab) => element('w:tab', {
      'w:val': tab.align, 'w:pos': twips(tab.at), 'w:leader': 'leader' in tab ? tab.leader : undefined,
    }))))
  }
  if (style.spaceBefore !== undefined) next = merged(next, 'w:spacing', { 'w:before': wide(style.spaceBefore), 'w:beforeLines': undefined, 'w:beforeAutospacing': undefined })
  if (style.spaceAfter !== undefined) next = merged(next, 'w:spacing', { 'w:after': wide(style.spaceAfter), 'w:afterLines': undefined, 'w:afterAutospacing': undefined })
  if (style.lineSpacing !== undefined) {
    const { lineSpacing } = style
    next = merged(next, 'w:spacing', lineSpacing === null ? { 'w:line': undefined, 'w:lineRule': undefined } : typeof lineSpacing === 'number' ? { 'w:line': Math.round(lineSpacing * 240), 'w:lineRule': 'auto' } : { 'w:line': twips(lineSpacing.points), 'w:lineRule': 'exact' })
  }
  if (style.indent !== undefined) next = merged(next, 'w:ind', { 'w:left': wide(style.indent), 'w:leftChars': undefined, 'w:start': undefined, 'w:startChars': undefined })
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
    ['w:top', style.lineAbove], ['w:left', style.lineLeft], ['w:bottom', style.lineBelow], ['w:right', style.lineRight], ['w:between', style.lineBetween],
  ] as const) {
    if (line === undefined) continue
    const before = child(next, 'w:pBdr') ?? element('w:pBdr')
    const alias = name === 'w:left' ? 'w:start' : name === 'w:right' ? 'w:end' : undefined
    const edges = alias === undefined ? before : drop(before, alias)
    const side = alias === undefined ? undefined : child(before, alias) ?? child(before, name)
    const space = line === 'none' ? wholeOf(side?.attributes['w:space']) : 4
    const borders = line === null ? drop(edges, name) : put(edges, lineElement(name, line, theme, space))
    next = borders.children.length === 0 ? drop(next, 'w:pBdr') : put(next, borders)
  }
  return next
}
