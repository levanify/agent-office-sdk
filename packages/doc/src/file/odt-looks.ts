import { element, type Element } from '@office/ooxml'
import { add, lengthOf, setting, twips } from '../model/tree.ts'

export type OdtLook = Readonly<Record<string, string>>
const farthest = 1584
export const length = (text: string | undefined): number | undefined => {
  const value = lengthOf(text !== undefined && /[a-z]$/i.test(text) ? text : undefined)
  return value === undefined ? undefined : Math.max(-farthest, Math.min(farthest, value))
}
export function colour(text: string | undefined): string | undefined {
  const found = /^#([0-9a-f]{6})$/i.exec(text ?? '')
  return found?.[1]?.toUpperCase()
}
const strokes: ReadonlyMap<string, string> = new Map([
  ['solid', 'single'],
  ['double', 'double'],
  ['dotted', 'dotted'],
  ['dashed', 'dashed'],
  ['ridge', 'ridge'],
  ['groove', 'groove'],
  ['inset', 'inset'],
  ['outset', 'outset'],
])
function border(name: string, said: string, padding: string | undefined): Element {
  const words = said.trim().split(/\s+/)
  const width = words.map(length).find((w) => w !== undefined) ?? 0.5
  const kind = words.map((w) => strokes.get(w)).find((k) => k !== undefined)
  return element(name, {
    'w:val': kind ?? 'nil',
    'w:sz': kind === undefined ? undefined : Math.max(2, Math.min(96, Math.round(Math.abs(width) * 8))),
    'w:space': kind === undefined ? undefined : Math.max(0, Math.min(31, Math.round(length(padding) ?? 0))),
    'w:color': kind === undefined ? undefined : (words.map(colour).find((c) => c !== undefined) ?? 'auto'),
  })
}
export function borders(look: OdtLook, name: 'w:pBdr' | 'w:tcBorders'): Element | undefined {
  const edges = ['top', 'left', 'bottom', 'right'].flatMap((side) => {
    const said = look[`fo:border-${side}`] ?? look['fo:border']
    return said === undefined
      ? []
      : [border(`w:${side}`, said, name === 'w:pBdr' ? (look[`fo:padding-${side}`] ?? look['fo:padding']) : undefined)]
  })
  return edges.length === 0 ? undefined : element(name, {}, edges)
}
export const shade = (said: string): Element =>
  element('w:shd', { 'w:val': 'clear', 'w:color': 'auto', 'w:fill': colour(said) ?? 'auto' })
const lines: ReadonlyMap<string, string> = new Map([
  ['none', 'none'],
  ['dotted', 'dotted'],
  ['dash', 'dash'],
  ['long-dash', 'dashLong'],
  ['dot-dash', 'dotDash'],
  ['dot-dot-dash', 'dotDotDash'],
  ['wave', 'wave'],
])
function raised(said: string): string {
  const first = said.trim().split(/\s+/)[0] ?? ''
  const share = Number.parseFloat(first)
  return first === 'super' || share > 0 ? 'superscript' : first === 'sub' || share < 0 ? 'subscript' : 'baseline'
}
export function sizeOf(look: OdtLook, parent: number): number {
  const said = look['fo:font-size']
  const size = said?.endsWith('%') === true ? (parent * Number.parseFloat(said)) / 100 : length(said)
  return size !== undefined && Number.isFinite(size) && size >= 1 ? Math.min(400, size) : parent
}
function fonts(look: OdtLook, faces: ReadonlyMap<string, string>): Element | undefined {
  const named = (kind: string): string | undefined => {
    const said = look[`style:font-name${kind}`],
      family = look[kind === '' ? 'fo:font-family' : `style:font-family${kind}`]
    const name = (said === undefined ? undefined : (faces.get(said) ?? said)) ?? family
    const plain = name?.replaceAll(/["';<>]/g, '').trim()
    return plain === undefined || plain === '' ? undefined : plain.slice(0, 80)
  }
  const latin = named(''),
    asian = named('-asian'),
    complex = named('-complex')
  return latin === undefined && asian === undefined && complex === undefined
    ? undefined
    : element('w:rFonts', { 'w:ascii': latin, 'w:hAnsi': latin, 'w:eastAsia': asian, 'w:cs': complex })
}
export function runProperties(
  look: OdtLook,
  size: number | undefined,
  faces: ReadonlyMap<string, string>,
  style?: string,
): Element {
  let made = element('w:rPr')
  const put = (next: Element | undefined): void => {
    if (next !== undefined) made = add(made, next)
  }
  const flag = (key: string, names: readonly string[], on: (said: string) => boolean): void => {
    const said = look[key]
    if (said !== undefined) for (const name of names) put(setting(name, on(said)))
  }
  if (style !== undefined) put(setting('w:rStyle', style))
  put(fonts(look, faces))
  flag('fo:font-weight', ['w:b', 'w:bCs'], (said) => said === 'bold' || Number(said) >= 600)
  flag('fo:font-style', ['w:i', 'w:iCs'], (said) => said !== 'normal')
  flag('fo:text-transform', ['w:caps'], (said) => said === 'uppercase')
  flag('fo:font-variant', ['w:smallCaps'], (said) => said === 'small-caps')
  const double = look['style:text-line-through-type'] === 'double'
  flag('style:text-line-through-style', [double ? 'w:dstrike' : 'w:strike'], (said) => said !== 'none')
  flag('text:display', ['w:vanish'], (said) => said === 'none')
  const ink = colour(look['fo:color'])
  if (['true', '1'].includes(look['style:use-window-font-color'] ?? '')) put(setting('w:color', 'auto'))
  else if (ink !== undefined) put(setting('w:color', ink))
  const spacing = look['fo:letter-spacing'] === 'normal' ? 0 : length(look['fo:letter-spacing'])
  if (spacing !== undefined) put(setting('w:spacing', twips(spacing)))
  if (size !== undefined) for (const name of ['w:sz', 'w:szCs']) put(setting(name, Math.round(size * 2)))
  const under = look['style:text-underline-style']
  if (under !== undefined) {
    const solid = look['style:text-underline-type'] === 'double' ? 'double' : 'single'
    put(setting('w:u', lines.get(under) ?? solid))
  }
  const back = look['fo:background-color']
  if (back !== undefined) put(shade(back))
  const position = look['style:text-position']
  if (position !== undefined) put(setting('w:vertAlign', raised(position)))
  const language = look['fo:language'],
    country = look['fo:country']
  if (/^[a-z]{2,3}$/i.test(language ?? '') && language !== undefined)
    put(setting('w:lang', /^[a-z]{2}$/i.test(country ?? '') ? `${language}-${country ?? ''}` : language))
  return made
}
const alignments: ReadonlyMap<string, string> = new Map([
  ['start', 'left'],
  ['left', 'left'],
  ['center', 'center'],
  ['end', 'right'],
  ['right', 'right'],
  ['justify', 'both'],
])
function spacing(look: OdtLook): Element | undefined {
  const before = length(look['fo:margin-top'] ?? look['fo:margin']),
    after = length(look['fo:margin-bottom'] ?? look['fo:margin']),
    said = look['fo:line-height'],
    least = length(look['style:line-height-at-least'])
  const isLeast = said === 'normal' && least !== undefined && least > 0
  const share = isLeast
    ? undefined
    : said === 'normal'
      ? 100
      : said?.endsWith('%') === true
        ? Number.parseFloat(said)
        : undefined
  const exact = share === undefined && !isLeast ? length(said) : undefined
  const line =
    share !== undefined && share >= 10 && share <= 1000
      ? ([Math.round(share * 2.4), 'auto'] as const)
      : exact !== undefined && exact > 0
        ? ([twips(exact), 'exact'] as const)
        : least !== undefined && least > 0
          ? ([twips(least), 'atLeast'] as const)
          : undefined
  if (before === undefined && after === undefined && line === undefined) return undefined
  return element('w:spacing', {
    'w:before': before === undefined ? undefined : twips(Math.max(0, before)),
    'w:after': after === undefined ? undefined : twips(Math.max(0, after)),
    'w:line': line?.[0],
    'w:lineRule': line?.[1],
  })
}
function indents(look: OdtLook): Element | undefined {
  const left = length(look['fo:margin-left'] ?? look['fo:margin']),
    right = length(look['fo:margin-right'] ?? look['fo:margin']),
    first = length(look['fo:text-indent'])
  return left === undefined && right === undefined && first === undefined
    ? undefined
    : element('w:ind', {
        'w:left': left === undefined ? undefined : twips(left),
        'w:right': right === undefined ? undefined : twips(right),
        'w:firstLine': first === undefined || first < 0 ? undefined : twips(first),
        'w:hanging': first === undefined || first >= 0 ? undefined : twips(-first),
      })
}
export interface OdtTabs {
  readonly own: readonly Element[]
  readonly inherited: readonly Element[]
}
export interface ParagraphExtras {
  readonly style?: string | undefined
  readonly outline?: number | undefined
  readonly list?: Element | undefined
  readonly tabs?: OdtTabs | undefined
  readonly pageBreak?: boolean
  readonly left?: number | undefined
}
const tabKinds: ReadonlyMap<string, string> = new Map([
  ['left', 'left'],
  ['center', 'center'],
  ['right', 'right'],
  ['char', 'decimal'],
])
const placeOf = (tab: Element): number | undefined => {
  const at = length(tab.attributes['style:position'])
  return at === undefined ? undefined : twips(at)
}
function leaderOf(tab: Element): string | undefined {
  const said = tab.attributes['style:leader-style']
  return said === 'dotted' ? 'dot' : said === 'solid' ? 'underscore' : said === 'dash' ? 'hyphen' : undefined
}
function tabsOf(tabs: OdtTabs | undefined): readonly Element[] {
  if (tabs === undefined) return []
  const own = tabs.own.slice(0, 60),
    kept = new Set(own.map(placeOf))
  return [
    ...tabs.inherited.slice(0, 60).flatMap((tab) => {
      const at = placeOf(tab)
      return at === undefined || kept.has(at) ? [] : [element('w:tab', { 'w:val': 'clear', 'w:pos': at })]
    }),
    ...own.flatMap((tab) => {
      const at = placeOf(tab),
        kind = tabKinds.get(tab.attributes['style:type'] ?? 'left') ?? 'left'
      return at === undefined ? [] : [element('w:tab', { 'w:val': kind, 'w:leader': leaderOf(tab), 'w:pos': at })]
    }),
  ]
}
export function paragraphProperties(look: OdtLook, extras: ParagraphExtras): Element {
  let made = element('w:pPr')
  const put = (next: Element | undefined): void => {
    if (next !== undefined) made = add(made, next)
  }
  const flag = (key: string, name: string, on: (said: string) => boolean): void => {
    const said = look[key]
    if (said !== undefined) put(setting(name, on(said)))
  }
  if (extras.style !== undefined) put(setting('w:pStyle', extras.style))
  flag('fo:keep-with-next', 'w:keepNext', (said) => said === 'always')
  flag('fo:keep-together', 'w:keepLines', (said) => said === 'always')
  if (extras.pageBreak === true) put(setting('w:pageBreakBefore', true))
  else flag('fo:break-before', 'w:pageBreakBefore', (said) => said === 'page')
  flag('fo:widows', 'w:widowControl', (said) => said !== '0')
  put(extras.list)
  flag('text:number-lines', 'w:suppressLineNumbers', (said) => said === 'false')
  put(borders(look, 'w:pBdr'))
  const back = look['fo:background-color']
  if (back !== undefined) put(shade(back))
  const stops = tabsOf(extras.tabs)
  if (stops.length > 0) put(element('w:tabs', {}, stops))
  flag('style:writing-mode', 'w:bidi', (said) => said.startsWith('rl'))
  put(spacing(look))
  const left = extras.left
  put(indents(left === undefined ? look : { 'fo:margin-left': `${left}pt`, ...look }))
  flag('style:contextual-spacing', 'w:contextualSpacing', (said) => said === 'true')
  const align = alignments.get(look['fo:text-align'] ?? '')
  if (align !== undefined) put(setting('w:jc', align))
  if (extras.outline !== undefined) put(setting('w:outlineLvl', extras.outline))
  return made
}
