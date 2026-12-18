import { power } from '@office/core'
import { attribute, child, elementsOf, numberAt, type Element } from '@office/ooxml'
import type { Surroundings } from './inherit.ts'
import { presetColours } from './preset-colours.data.ts'

export interface Ink { readonly colour: string; readonly opacity: number }
export interface Palette { readonly colours: ReadonlyMap<string, string> }
type Triple = readonly [number, number, number]
const near = (n: number): number => Math.min(1, Math.max(0, n))
const parts = (hex: string): Triple => { const n = Number.parseInt(hex.replace('#', ''), 16); return Number.isNaN(n) ? [0, 0, 0] : [(n >> 16 & 255) / 255, (n >> 8 & 255) / 255, (n & 255) / 255] }
const twoDigits = (n: number): string => { const level = Math.round(near(n) * 255); return level.toString(16).padStart(2, '0') }
const hexOf = (rgb: Triple): string => `#${rgb.map(twoDigits).join('').toUpperCase()}`
const each = ([a, b, c]: Triple, change: (n: number) => number): Triple => [change(a), change(b), change(c)]
const linear = (n: number): number => (n <= 0.04045 ? n / 12.92 : power((n + 0.055) / 1.055, 2.4))
const curved = (n: number): number => (n <= 0.0031308 ? n * 12.92 : 1.055 * power(n, 1 / 2.4) - 0.055)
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
const around = (n: number): number => ((n % 1) + 1) % 1

function changed(rgb: Triple, change: Element): Triple {
  const [hue, full, light] = toHsl(rgb), raw = numberAt(change, 'val') ?? 100_000, share = raw / 100_000
  switch (change.name) {
    case 'a:lumMod': return fromHsl([hue, full, near(light * share)])
    case 'a:lumOff': return fromHsl([hue, full, near(light + share)])
    case 'a:lum': return fromHsl([hue, full, near(share)])
    case 'a:satMod': return fromHsl([hue, near(full * share), light])
    case 'a:satOff': return fromHsl([hue, near(full + share), light])
    case 'a:sat': return fromHsl([hue, near(share), light])
    case 'a:hueMod': return fromHsl([around(hue * share), full, light])
    case 'a:hueOff': return fromHsl([around(hue + raw / 21_600_000), full, light])
    case 'a:hue': return fromHsl([around(raw / 21_600_000), full, light])
    case 'a:comp': return fromHsl([around(hue + 0.5), full, light])
    case 'a:shade': return each(rgb, (n) => curved(linear(n) * share))
    case 'a:tint': return each(rgb, (n) => curved(1 - (1 - linear(n)) * share))
    case 'a:inv': return each(rgb, (n) => curved(1 - linear(n)))
    case 'a:gray': { const grey = rgb[0] * 0.3 + rgb[1] * 0.59 + rgb[2] * 0.11; return [grey, grey, grey] }
    case 'a:gamma': return each(rgb, curved)
    case 'a:invGamma': return each(rgb, linear)
    case 'a:red': return [curved(share), rgb[1], rgb[2]]
    case 'a:green': return [rgb[0], curved(share), rgb[2]]
    case 'a:blue': return [rgb[0], rgb[1], curved(share)]
    default: return rgb
  }
}
const pick = (e: Element, name: string): number => (numberAt(e, name) ?? 0) / 100_000
function base(e: Element, palette: Palette, holder: Ink | undefined): Ink {
  const val = attribute(e, 'val') ?? '', ink = (colour: string): Ink => ({ colour: hexOf(parts(colour)), opacity: 1 })
  switch (e.name) {
    case 'a:srgbClr': return ink(val)
    case 'a:sysClr': return ink(attribute(e, 'lastClr') ?? (val === 'window' ? 'FFFFFF' : '000000'))
    case 'a:prstClr': return ink(presetColours.get(val) ?? '000000')
    case 'a:schemeClr': return val === 'phClr' ? holder ?? ink(palette.colours.get('accent1') ?? '000000') : ink(palette.colours.get(val) ?? '000000')
    case 'a:scrgbClr': return { colour: hexOf([curved(pick(e, 'r')), curved(pick(e, 'g')), curved(pick(e, 'b'))]), opacity: 1 }
    case 'a:hslClr': return { colour: hexOf(fromHsl([(numberAt(e, 'hue') ?? 0) / 21_600_000, pick(e, 'sat'), pick(e, 'lum')])), opacity: 1 }
    default: return ink('000000')
  }
}
export const isColour = (e: Element): boolean => e.name.startsWith('a:') && e.name.endsWith('Clr')
export function inkOf(e: Element, palette: Palette, holder?: Ink): Ink {
  const from = base(e, palette, holder)
  let rgb = parts(from.colour), { opacity } = from
  for (const change of elementsOf(e)) {
    const share = (numberAt(change, 'val') ?? 100_000) / 100_000
    if (change.name === 'a:alpha') opacity = near(share)
    else if (change.name === 'a:alphaMod') opacity = near(opacity * share)
    else if (change.name === 'a:alphaOff') opacity = near(opacity + share)
    else rgb = changed(rgb, change)
  }
  return { colour: hexOf(rgb), opacity }
}
export const inkIn = (holder: Element | undefined, palette: Palette, placeholder?: Ink): Ink | undefined => { const e = holder === undefined ? undefined : elementsOf(holder).find(isColour); return e === undefined ? undefined : inkOf(e, palette, placeholder) }
export const mixed = (over: string, under: string, share: number): string => { const a = parts(over), b = parts(under); return hexOf([a[0] * share + b[0] * (1 - share), a[1] * share + b[1] * (1 - share), a[2] * share + b[2] * (1 - share)]) }

const usual: Readonly<Record<string, string>> = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' } as const
const plain: readonly (readonly [string, string])[] = [['dk1', '000000'], ['lt1', 'FFFFFF'], ['dk2', '44546A'], ['lt2', 'E7E6E6'], ['accent1', '4472C4'], ['accent2', 'ED7D31'], ['accent3', 'A5A5A5'], ['accent4', 'FFC000'], ['accent5', '5B9BD5'], ['accent6', '70AD47'], ['hlink', '0563C1'], ['folHlink', '954F72']]
export function paletteOf(around: Pick<Surroundings, 'theme' | 'colourMap'>): Palette {
  const scheme = child(child(around.theme, 'a:themeElements'), 'a:clrScheme'), colours = new Map(plain)
  for (const slot of scheme === undefined ? [] : elementsOf(scheme)) { const ink = inkIn(slot, { colours }); if (ink !== undefined) colours.set(slot.name.slice(2), ink.colour) }
  const own = new Map(colours)
  for (const name of ['bg1', 'tx1', 'bg2', 'tx2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']) { const found = own.get(around.colourMap.get(name) ?? usual[name] ?? name); if (found !== undefined) colours.set(name, found) }
  return { colours }
}
