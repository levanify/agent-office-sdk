import type { Line } from '../model/lines.ts'
import type { ParagraphFormat } from '../model/paragraph-format.ts'
import { textBackground, type RunFormat } from '../model/run-format.ts'

export type HtmlLook = Readonly<Record<string, string>>
export const pt = (value: number): string => `${Math.round(value * 100) / 100}pt`
export const cssText = (text: string): string =>
  `"${text.replaceAll(/[^ \w.,:()\-\u00A0-\uD7FF]/gu, (sign) => `\\${(sign.codePointAt(0) ?? 32).toString(16)} `)}"`
const fallback = (font: string): string =>
  /courier|mono|consolas/i.test(font)
    ? 'monospace'
    : /times|serif|georgia|cambria|garamond/i.test(font) && !/sans/i.test(font)
      ? 'serif'
      : 'sans-serif'
export function textCss(look: RunFormat): HtmlLook {
  return {
    'font-family': `${cssText(look.font)},${fallback(look.font)}`,
    'font-size': pt(look.size),
    'font-weight': look.bold ? 'bold' : 'normal',
    'font-style': look.italic ? 'italic' : 'normal',
    color: look.colour ?? '#000000',
    'text-transform': look.caps ? 'uppercase' : 'none',
    'font-variant': look.smallCaps ? 'small-caps' : 'normal',
    'letter-spacing': look.spacing === 0 ? 'normal' : pt(look.spacing),
  }
}
const underlines: ReadonlyMap<string, string> = new Map([
  ['double', 'double'],
  ['wavyDouble', 'double'],
  ['dotted', 'dotted'],
  ['dottedHeavy', 'dotted'],
  ['dash', 'dashed'],
  ['dashedHeavy', 'dashed'],
  ['dashLong', 'dashed'],
  ['wave', 'wavy'],
  ['wavyHeavy', 'wavy'],
])
export function runCss(look: RunFormat): HtmlLook {
  const { underline, raised } = look,
    isStruck = look.strike || look.doubleStrike,
    back = textBackground(look),
    lines = [underline === undefined ? '' : 'underline', isStruck ? 'line-through' : ''].filter((word) => word !== '')
  const kind = underline === undefined ? undefined : underlines.get(underline)
  const ends = [kind, underline === undefined ? undefined : look.underlineColour].filter((word) => word !== undefined)
  return {
    ...(lines.length === 0 ? {} : { 'text-decoration': [...lines, ...ends].join(' ') }),
    ...(back === undefined ? {} : { 'background-color': back }),
    ...(raised === undefined
      ? {}
      : {
          'vertical-align': raised === 'superscript' ? 'super' : 'sub',
          'font-size': pt(look.size * 0.65),
          'line-height': '0',
        }),
  }
}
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
export const lineCss = (line: Line | undefined): string =>
  line === undefined || line.kind === 'nil' || line.kind === 'none'
    ? 'none'
    : `${pt(line.width)} ${strokes.get(line.kind) ?? 'solid'} ${line.colour}`
const alignments = { left: 'start', center: 'center', right: 'end', both: 'justify', distribute: 'justify' } as const
export function paragraphCss(format: ParagraphFormat): HtmlLook {
  const { line, lineRule, borders } = format,
    space = (side: Line | undefined): string => pt(side?.space ?? 0)
  const drawn = Object.values(borders).some((side) => side !== undefined)
  return {
    'text-align': alignments[format.align],
    margin: `${pt(format.before)} ${pt(format.right)} ${pt(format.after)} ${pt(format.left)}`,
    'text-indent': pt(format.first),
    'line-height':
      lineRule === 'auto' ? String(Math.round(line * 120) / 100) : lineRule === 'exact' ? pt(line) : 'normal',
    'background-color': format.fill ?? 'transparent',
    direction: format.rightToLeft ? 'rtl' : 'ltr',
    border: 'none',
    padding: '0',
    ...(drawn
      ? {
          'border-top': lineCss(borders.top),
          'border-right': lineCss(borders.right),
          'border-bottom': lineCss(borders.bottom),
          'border-left': lineCss(borders.left),
          padding: [borders.top, borders.right, borders.bottom, borders.left].map(space).join(' '),
        }
      : {}),
  }
}
export const changedCss = (look: HtmlLook, under: HtmlLook): HtmlLook =>
  Object.fromEntries(Object.entries(look).filter(([name, value]) => under[name] !== value))
export const cssOf = (look: HtmlLook): string | undefined => {
  const said = Object.entries(look).map(([name, value]) => `${name}:${value}`)
  return said.length === 0 ? undefined : said.join(';')
}
