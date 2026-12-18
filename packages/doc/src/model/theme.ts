import { at, child, elementsOf, type Element } from '@office/ooxml'
import { wholeOf } from './tree.ts'

export interface Theme {
  readonly colours: ReadonlyMap<string, string>
  readonly major: Typefaces
  readonly minor: Typefaces
}
export interface Typefaces { readonly latin: string; readonly eastAsian: string; readonly complex: string }

const usual: readonly (readonly [string, string])[] = [['dk1', '000000'], ['lt1', 'FFFFFF'], ['dk2', '1F497D'], ['lt2', 'EEECE1'], ['accent1', '4F81BD'], ['accent2', 'C0504D'], ['accent3', '9BBB59'], ['accent4', '8064A2'], ['accent5', '4BACC6'], ['accent6', 'F79646'], ['hlink', '0000FF'], ['folHlink', '800080']]
const slots: ReadonlyMap<string, string> = new Map([
  ['dark1', 'dk1'], ['light1', 'lt1'], ['dark2', 'dk2'], ['light2', 'lt2'], ['text1', 'dk1'], ['background1', 'lt1'], ['text2', 'dk2'], ['background2', 'lt2'], ['tx1', 'dk1'], ['bg1', 'lt1'], ['tx2', 'dk2'], ['bg2', 'lt2'],
  ['hyperlink', 'hlink'], ['followedHyperlink', 'folHlink'],
])

const typefaces = (fonts: Element | undefined): Typefaces => ({
  latin: child(fonts, 'a:latin')?.attributes['typeface'] ?? '',
  eastAsian: child(fonts, 'a:ea')?.attributes['typeface'] ?? '',
  complex: child(fonts, 'a:cs')?.attributes['typeface'] ?? '',
})
export function readTheme(root: Element | undefined): Theme {
  const scheme = at(root, 'a:themeElements', 'a:clrScheme'), fonts = at(root, 'a:themeElements', 'a:fontScheme')
  const found = scheme === undefined ? [] : elementsOf(scheme).flatMap((slot) => {
    const colour = elementsOf(slot)[0], value = colour?.attributes['lastClr'] ?? colour?.attributes['val']
    return value === undefined ? [] : [[slot.name.slice(2), value.toUpperCase()] as const]
  })
  return { colours: new Map([...usual, ...found]), major: typefaces(child(fonts, 'a:majorFont')), minor: typefaces(child(fonts, 'a:minorFont')) }
}

const pair = (hex: string, at: number): number => wholeOf(hex.slice(at, at + 2), 16) ?? 0
const byte = (n: number): number => Math.max(0, Math.min(255, Math.round(n)))
const written = (n: number): string => byte(n).toString(16).padStart(2, '0').toUpperCase()
export const mixed = (hex: string, towards: number, part: number): string => [0, 2, 4].map((i) => written(pair(hex, i) * part + towards * (1 - part))).join('')

export function colourIn(theme: Theme, e: Element | undefined, kind: 'text' | 'fill' | 'border' = 'text'): string | undefined {
  if (e === undefined) return undefined
  const prefix = kind === 'fill' ? 'w:themeFill' : 'w:themeColor', plain = e.attributes[kind === 'fill' ? 'w:fill' : kind === 'border' || e.name !== 'w:color' ? 'w:color' : 'w:val']
  const named = e.attributes[prefix], base = named === undefined ? undefined : theme.colours.get(slots.get(named) ?? named)
  if (base !== undefined) {
    const tint = e.attributes[`${kind === 'fill' ? 'w:themeFillTint' : 'w:themeTint'}`], shade = e.attributes[`${kind === 'fill' ? 'w:themeFillShade' : 'w:themeShade'}`]
    const tinted = tint === undefined ? base : mixed(base, 255, Number.parseInt(tint, 16) / 255)
    return `#${shade === undefined ? tinted : mixed(tinted, 0, Number.parseInt(shade, 16) / 255)}`
  }
  return plain === undefined || !/^#?[0-9a-fA-F]{6}$/.test(plain) ? undefined : `#${plain.replace('#', '').toUpperCase()}`
}

const highlights: ReadonlyMap<string, string> = new Map([
  ['yellow', '#FFFF00'], ['green', '#00FF00'], ['cyan', '#00FFFF'], ['magenta', '#FF00FF'], ['blue', '#0000FF'], ['red', '#FF0000'], ['darkBlue', '#000080'], ['darkCyan', '#008080'], ['darkGreen', '#008000'],
  ['darkMagenta', '#800080'], ['darkRed', '#800000'], ['darkYellow', '#808000'], ['darkGray', '#808080'], ['lightGray', '#C0C0C0'], ['black', '#000000'], ['white', '#FFFFFF'],
])
export const highlightColour = (name: string | undefined): string | undefined => (name === undefined ? undefined : highlights.get(name))
export const highlightNames = ['yellow', 'green', 'cyan', 'magenta', 'blue', 'red', 'darkBlue', 'darkCyan', 'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'darkGray', 'lightGray', 'black', 'white'] as const
