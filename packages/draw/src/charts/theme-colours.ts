import { power } from '@office/core'
import { attribute, child, elementsOf, numberAt, type Element } from '@office/ooxml'

export interface ChartTheme { readonly colours: ReadonlyMap<string, string>; readonly heading: string; readonly body: string }
export const plainTheme = (): ChartTheme => ({
  colours: new Map([['dk1', '000000'], ['lt1', 'FFFFFF'], ['dk2', '44546A'], ['lt2', 'E7E6E6'], ['accent1', '4472C4'], ['accent2', 'ED7D31'], ['accent3', 'A5A5A5'], ['accent4', 'FFC000'], ['accent5', '5B9BD5'], ['accent6', '70AD47'], ['hlink', '0563C1'], ['folHlink', '954F72']]),
  heading: 'Calibri Light', body: 'Calibri',
})
export interface Shade { readonly colour: string; readonly opacity: number }
const usual: ReadonlyMap<string, string> = new Map([['tx1', 'dk1'], ['tx2', 'dk2'], ['bg1', 'lt1'], ['bg2', 'lt2'], ['phClr', 'accent1']])
const named: ReadonlyMap<string, string> = new Map([['black', '000000'], ['white', 'FFFFFF'], ['red', 'FF0000'], ['green', '008000'], ['blue', '0000FF'], ['yellow', 'FFFF00'], ['gray', '808080'], ['grey', '808080'], ['ltGray', 'D3D3D3'], ['dkGray', 'A9A9A9'], ['orange', 'FFA500'], ['navy', '000080']])
type Triple = readonly [number, number, number]
const near = (n: number): number => Math.min(1, Math.max(0, n))
const parts = (hex: string): Triple => { const n = Number.parseInt(hex.replace('#', ''), 16); return Number.isNaN(n) ? [0, 0, 0] : [(n >> 16 & 255) / 255, (n >> 8 & 255) / 255, (n & 255) / 255] }
const twoDigits = (n: number): string => { const level = Math.round(near(n) * 255); return level.toString(16).padStart(2, '0') }
const hexOf = (rgb: Triple): string => `#${rgb.map(twoDigits).join('').toUpperCase()}`
function toHsl([r, g, b]: Triple): Triple {
  const most = Math.max(r, g, b), least = Math.min(r, g, b), light = (most + least) / 2, span = most - least
  if (span === 0) return [0, 0, light]
  const hue = most === r ? ((g - b) / span + 6) % 6 : most === g ? (b - r) / span + 2 : (r - g) / span + 4
  return [hue / 6, span / (1 - Math.abs(2 * light - 1)), light]
}
function fromHsl([hue, full, light]: Triple): Triple {
  const span = (1 - Math.abs(2 * light - 1)) * full, at = (n: number): number => { const k = (n + hue * 12) % 12; return light - span / 2 * Math.max(-1, Math.min(k - 3, 9 - k, 1)) }
  return [at(0), at(8), at(4)]
}
const linear = (n: number): number => (n <= 0.04045 ? n / 12.92 : power((n + 0.055) / 1.055, 2.4)), curved = (n: number): number => (n <= 0.0031308 ? n * 12.92 : 1.055 * power(n, 1 / 2.4) - 0.055)
const each3 = ([a, b, c]: Triple, change: (n: number) => number): Triple => [change(a), change(b), change(c)]

function changed(rgb: Triple, name: string, share: number): Triple {
  const [hue, full, light] = toHsl(rgb)
  switch (name) {
    case 'a:lumMod': return fromHsl([hue, full, near(light * share)])
    case 'a:lumOff': return fromHsl([hue, full, near(light + share)])
    case 'a:satMod': return fromHsl([hue, near(full * share), light])
    case 'a:satOff': return fromHsl([hue, near(full + share), light])
    case 'a:shade': return each3(rgb, (n) => curved(linear(n) * share))
    case 'a:tint': return each3(rgb, (n) => curved(1 - (1 - linear(n)) * share))
    case 'a:inv': return each3(rgb, (n) => 1 - n)
    case 'a:gray': { const grey = rgb[0] * 0.3 + rgb[1] * 0.59 + rgb[2] * 0.11; return [grey, grey, grey] }
    default: return rgb
  }
}
function base(e: Element, theme: ChartTheme, holder: string | undefined): string {
  const val = attribute(e, 'val') ?? ''
  switch (e.name) {
    case 'a:srgbClr': return val
    case 'a:sysClr': return attribute(e, 'lastClr') ?? (val === 'window' ? 'FFFFFF' : '000000')
    case 'a:prstClr': return named.get(val) ?? '808080'
    case 'a:schemeClr': return (val === 'phClr' ? holder : undefined) ?? theme.colours.get(val) ?? theme.colours.get(usual.get(val) ?? '') ?? '000000'
    case 'a:scrgbClr': return hexOf([curved((numberAt(e, 'r') ?? 0) / 100_000), curved((numberAt(e, 'g') ?? 0) / 100_000), curved((numberAt(e, 'b') ?? 0) / 100_000)])
    case 'a:hslClr': return hexOf(fromHsl([(numberAt(e, 'hue') ?? 0) / 21_600_000, (numberAt(e, 'sat') ?? 0) / 100_000, (numberAt(e, 'lum') ?? 0) / 100_000]))
    default: return '000000'
  }
}
export function shadeOf(holder: Element | undefined, theme: ChartTheme, placeholder?: string): Shade | undefined {
  const e = holder === undefined ? undefined : elementsOf(holder).find((c) => c.name.endsWith('Clr'))
  if (e === undefined) return undefined
  let rgb = parts(base(e, theme, placeholder)), opacity = 1
  for (const change of elementsOf(e)) {
    const share = (numberAt(change, 'val') ?? 100_000) / 100_000
    if (change.name === 'a:alpha') opacity = near(share)
    else rgb = changed(rgb, change.name, share)
  }
  return { colour: hexOf(rgb), opacity }
}
export const themeShade = (name: string, theme: ChartTheme): Shade => ({ colour: `#${(theme.colours.get(name) ?? theme.colours.get(usual.get(name) ?? '') ?? '000000').replace('#', '')}`, opacity: 1 })
export const blend = (over: string, under: string, share: number): string => { const a = parts(over), b = parts(under); return hexOf([a[0] * share + b[0] * (1 - share), a[1] * share + b[1] * (1 - share), a[2] * share + b[2] * (1 - share)]) }
export const isDark = (colour: string): boolean => { const [r, g, b] = parts(colour); return r * 0.3 + g * 0.59 + b * 0.11 < 0.55 }
export const childFill = (look: Element | undefined): Element | undefined => (look === undefined ? undefined : elementsOf(look).find((e) => /^a:(no|solid|grad|patt|blip|grp)Fill$/.test(e.name)))
export const linePart = (look: Element | undefined): Element | undefined => child(look, 'a:ln')
