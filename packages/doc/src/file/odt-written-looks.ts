import type { Edges, Line } from '../model/lines.ts'
import type { ParagraphFormat } from '../model/paragraph-format.ts'
import { finishedRun, textBackground, type PartialRun, type RunFormat } from '../model/run-format.ts'
import type { OdtLook } from './odt-looks.ts'

export const pt = (value: number): string => `${Math.round(value * 1000) / 1000}pt`
const strokes: ReadonlyMap<string, string> = new Map([
  ['double', 'double'],
  ['dotted', 'dotted'],
  ['dashed', 'dashed'],
  ['dashSmallGap', 'dashed'],
  ['ridge', 'ridge'],
  ['groove', 'groove'],
  ['inset', 'inset'],
  ['outset', 'outset'],
])
const stroke = (line: Line | undefined): string =>
  line === undefined || line.kind === 'nil' || line.kind === 'none'
    ? 'none'
    : `${pt(line.width)} ${strokes.get(line.kind) ?? 'solid'} ${line.colour}`
export const edgeLook = (lines: Partial<Edges<Line | undefined>>): OdtLook => ({
  'fo:border-top': stroke(lines.top),
  'fo:border-left': stroke(lines.left),
  'fo:border-bottom': stroke(lines.bottom),
  'fo:border-right': stroke(lines.right),
})
export const paddingLook = (padding: Edges<number>): OdtLook => ({
  'fo:padding-top': pt(padding.top),
  'fo:padding-left': pt(padding.left),
  'fo:padding-bottom': pt(padding.bottom),
  'fo:padding-right': pt(padding.right),
})
const alignments = { left: 'start', center: 'center', right: 'end', both: 'justify', distribute: 'justify' } as const
export function paragraphLook(format: ParagraphFormat, startsPage: boolean): OdtLook {
  const { line, lineRule, borders } = format,
    always = (on: boolean): string => (on ? 'always' : 'auto'),
    space = (side: Line | undefined): number => side?.space ?? 0
  return {
    'fo:text-align': alignments[format.align],
    'fo:margin-left': pt(format.left),
    'fo:margin-right': pt(format.right),
    'fo:text-indent': pt(format.first),
    'fo:margin-top': pt(format.before),
    'fo:margin-bottom': pt(format.after),
    'fo:line-height': lineRule === 'auto' ? `${Math.round(line * 100)}%` : lineRule === 'exact' ? pt(line) : 'normal',
    'style:line-height-at-least': pt(lineRule === 'atLeast' ? line : 0),
    'style:contextual-spacing': String(format.contextual),
    'fo:keep-with-next': always(format.keepNext),
    'fo:keep-together': always(format.keepLines),
    'fo:widows': format.widows ? '2' : '0',
    'fo:orphans': format.widows ? '2' : '0',
    'fo:break-before': startsPage ? 'page' : 'auto',
    'style:writing-mode': format.rightToLeft ? 'rl-tb' : 'lr-tb',
    'text:number-lines': String(!format.suppressLineNumbers),
    'fo:background-color': format.fill ?? 'transparent',
    ...edgeLook(borders),
    ...paddingLook({
      top: space(borders.top),
      left: space(borders.left),
      bottom: space(borders.bottom),
      right: space(borders.right),
    }),
  }
}
const underlines: ReadonlyMap<string, string> = new Map([
  ['dotted', 'dotted'],
  ['dottedHeavy', 'dotted'],
  ['dash', 'dash'],
  ['dashedHeavy', 'dash'],
  ['dashLong', 'long-dash'],
  ['dashLongHeavy', 'long-dash'],
  ['dotDash', 'dot-dash'],
  ['dashDotHeavy', 'dot-dash'],
  ['dotDotDash', 'dot-dot-dash'],
  ['dashDotDotHeavy', 'dot-dot-dash'],
  ['wave', 'wave'],
  ['wavyHeavy', 'wave'],
  ['wavyDouble', 'wave'],
])
const family = (name: string): string => `'${name.replaceAll(/["';<>]/g, '')}'`
export function textLook(look: RunFormat): OdtLook {
  const { underline } = look,
    size = pt(look.size),
    weight = look.bold ? 'bold' : 'normal',
    slant = look.italic ? 'italic' : 'normal',
    [language, country] = (look.language ?? '').split('-')
  return {
    'fo:font-family': family(look.font),
    'style:font-family-asian': family(look.eastAsianFont),
    'style:font-family-complex': family(look.complexFont),
    'fo:font-size': size,
    'style:font-size-asian': size,
    'style:font-size-complex': size,
    'fo:font-weight': weight,
    'style:font-weight-asian': weight,
    'style:font-weight-complex': weight,
    'fo:font-style': slant,
    'style:font-style-asian': slant,
    'style:font-style-complex': slant,
    'style:use-window-font-color': String(look.colour === undefined),
    'fo:color': look.colour ?? '#000000',
    'fo:background-color': textBackground(look) ?? 'transparent',
    'fo:text-transform': look.caps ? 'uppercase' : 'none',
    'fo:font-variant': look.smallCaps ? 'small-caps' : 'normal',
    'fo:letter-spacing': look.spacing === 0 ? 'normal' : pt(look.spacing),
    'style:text-underline-style': underline === undefined ? 'none' : (underlines.get(underline) ?? 'solid'),
    'style:text-underline-type': underline === 'double' || underline === 'wavyDouble' ? 'double' : 'single',
    'style:text-underline-color': look.underlineColour ?? 'font-color',
    'style:text-line-through-style': look.strike || look.doubleStrike ? 'solid' : 'none',
    'style:text-line-through-type': look.doubleStrike ? 'double' : 'single',
    'style:text-position':
      look.raised === undefined ? '0% 100%' : look.raised === 'superscript' ? 'super 58%' : 'sub 58%',
    ...(language !== undefined && /^[a-z]{2,3}$/i.test(language)
      ? {
          'fo:language': language,
          'fo:country': country !== undefined && /^[a-z]{2}$/i.test(country) ? country : 'none',
        }
      : {}),
  }
}
const sources: ReadonlyMap<string, readonly (keyof RunFormat)[]> = new Map<string, readonly (keyof RunFormat)[]>([
  ['fo:font-family', ['font']],
  ['style:font-family-asian', ['eastAsianFont']],
  ['style:font-family-complex', ['complexFont']],
  ['fo:font-size', ['size']],
  ['style:font-size-asian', ['size']],
  ['style:font-size-complex', ['size']],
  ['fo:font-weight', ['bold']],
  ['style:font-weight-asian', ['bold']],
  ['style:font-weight-complex', ['bold']],
  ['fo:font-style', ['italic']],
  ['style:font-style-asian', ['italic']],
  ['style:font-style-complex', ['italic']],
  ['style:use-window-font-color', ['colour']],
  ['fo:color', ['colour']],
  ['fo:background-color', ['highlight', 'fill']],
  ['fo:text-transform', ['caps']],
  ['fo:font-variant', ['smallCaps']],
  ['fo:letter-spacing', ['spacing']],
  ['style:text-underline-style', ['underline']],
  ['style:text-underline-type', ['underline']],
  ['style:text-underline-color', ['underlineColour']],
  ['style:text-line-through-style', ['strike', 'doubleStrike']],
  ['style:text-line-through-type', ['doubleStrike']],
  ['style:text-position', ['raised']],
  ['fo:language', ['language']],
  ['fo:country', ['language']],
])
export const ownTextLook = (own: PartialRun): OdtLook =>
  Object.fromEntries(
    Object.entries(textLook(finishedRun(own))).filter(([name]) => sources.get(name)?.some((key) => key in own)),
  )
export const changedLook = (look: OdtLook, under: OdtLook): OdtLook =>
  Object.fromEntries(Object.entries(look).filter(([name, value]) => under[name] !== value))
