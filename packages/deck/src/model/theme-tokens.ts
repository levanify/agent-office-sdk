import { themeColours } from './style-input.ts'
import { Schema } from 'effect'
import { taking } from '@office/core'
import { at, child, element, withAttributes, withChild, withChildren, type Element } from '@office/ooxml'
import { paletteOf } from './colour.ts'
import type { DeckReader } from './deck.ts'
import type { SlideEntry } from './slides.ts'

const rgb = Schema.optional(Schema.String.check(Schema.isPattern(/^#[0-9a-fA-F]{6}$/)))
export const ThemeColors = taking({
  dark1: rgb,
  light1: rgb,
  dark2: rgb,
  light2: rgb,
  accent1: rgb,
  accent2: rgb,
  accent3: rgb,
  accent4: rgb,
  accent5: rgb,
  accent6: rgb,
  hyperlink: rgb,
  followedHyperlink: rgb,
})
const face = Schema.Trim.check(Schema.isMaxLength(100), Schema.isPattern(/^(?!\+)(?!.*\p{Cc}).*$/u))
const latin = Schema.optional(face.check(Schema.isMinLength(1)))
const script = Schema.optional(face)
export const ThemeFonts = taking({
  heading: latin,
  body: latin,
  headingEastAsian: script,
  bodyEastAsian: script,
  headingComplex: script,
  bodyComplex: script,
})
type Colors = typeof ThemeColors.Type
type Fonts = typeof ThemeFonts.Type
export type Filling<Whole> = { -readonly [Key in keyof Whole]: Whole[Key] }
export interface ThemeTokens {
  readonly colors: Colors
  readonly fonts: Fonts
}

const slot: Readonly<Record<keyof Colors, string>> = {
  dark1: 'a:dk1',
  light1: 'a:lt1',
  dark2: 'a:dk2',
  light2: 'a:lt2',
  accent1: 'a:accent1',
  accent2: 'a:accent2',
  accent3: 'a:accent3',
  accent4: 'a:accent4',
  accent5: 'a:accent5',
  accent6: 'a:accent6',
  hyperlink: 'a:hlink',
  followedHyperlink: 'a:folHlink',
}
export const fontNames = [
  'heading',
  'body',
  'headingEastAsian',
  'bodyEastAsian',
  'headingComplex',
  'bodyComplex',
] as const
const roles: Readonly<Record<keyof Fonts, readonly [string, string]>> = {
  heading: ['a:majorFont', 'a:latin'],
  body: ['a:minorFont', 'a:latin'],
  headingEastAsian: ['a:majorFont', 'a:ea'],
  bodyEastAsian: ['a:minorFont', 'a:ea'],
  headingComplex: ['a:majorFont', 'a:cs'],
  bodyComplex: ['a:minorFont', 'a:cs'],
}
export function designPath(deck: DeckReader, slide: SlideEntry): string | undefined {
  const layout = deck.related(slide.path, 'slideLayout')
  const master = layout === undefined ? undefined : deck.related(layout, 'slideMaster')
  return master === undefined ? undefined : deck.related(master, 'theme')
}
export function designFor(
  deck: DeckReader,
  slide: SlideEntry,
): (ThemeTokens & { readonly slides: readonly string[] }) | undefined {
  const path = designPath(deck, slide)
  const theme = path === undefined ? undefined : deck.tree(path)
  if (theme === undefined || theme.name !== 'a:theme') return undefined
  const palette = paletteOf({ theme, colourMap: new Map() })
  const colors: Filling<Colors> = {},
    fonts: Filling<Fonts> = {}
  for (const key of themeColours) colors[key] = palette.colours.get(slot[key].slice(2))
  const scheme = at(theme, 'a:themeElements', 'a:fontScheme')
  for (const key of fontNames) fonts[key] = at(scheme, ...roles[key])?.attributes['typeface']
  const slides = deck.slides.flatMap((entry, i) => (designPath(deck, entry) === path ? ['Slide ' + String(i + 1)] : []))
  return { colors, fonts, slides }
}

export function changedTheme(theme: Element, { colors, fonts }: ThemeTokens): Element | undefined {
  const root = child(theme, 'a:themeElements')
  let palette = child(root, 'a:clrScheme'),
    faces = child(root, 'a:fontScheme')
  if (theme.name !== 'a:theme' || root === undefined || palette === undefined || faces === undefined) return undefined
  for (const key of themeColours) {
    const value = colors[key]
    if (value === undefined) continue
    const old = child(palette, slot[key])
    if (old === undefined) return undefined
    palette = withChild(palette, withChildren(old, [element('a:srgbClr', { val: value.slice(1).toUpperCase() })]), [])
  }
  for (const key of fontNames) {
    const value = fonts[key]
    if (value === undefined) continue
    const [role, script] = roles[key]
    const list = child(faces, role),
      existing = child(list, script)
    if (list === undefined) return undefined
    const face = withAttributes(existing ?? element(script), { typeface: value })
    faces = withChild(faces, withChild(list, face, ['a:latin', 'a:ea', 'a:cs', 'a:font', 'a:extLst']), [])
  }
  return withChild(theme, withChild(withChild(root, palette, []), faces, []), [])
}
