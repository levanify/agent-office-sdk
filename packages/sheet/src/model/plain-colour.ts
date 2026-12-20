import type { Colour } from './style.ts'
import type { Theme } from './workbook.ts'
import { indexedColours } from './indexed-colours.data.ts'

const part = (hex: string, at: number): number => Number.parseInt(hex.slice(at, at + 2), 16) / 255
function twoDigits(share: number): string {
  const level = Math.round(Math.min(1, Math.max(0, share)) * 255)
  return level.toString(16).padStart(2, '0').toUpperCase()
}
function tinted(hex: string, tint: number): string {
  const r = part(hex, 1), g = part(hex, 3), b = part(hex, 5), most = Math.max(r, g, b), least = Math.min(r, g, b), light = (most + least) / 2, spread = most - least
  const strength = spread === 0 ? 0 : spread / (1 - Math.abs(2 * light - 1))
  const hue = spread === 0 ? 0 : most === r ? ((g - b) / spread + 6) % 6 : most === g ? (b - r) / spread + 2 : (r - g) / spread + 4
  const next = tint < 0 ? light * (1 + tint) : light * (1 - tint) + tint
  const c = (1 - Math.abs(2 * next - 1)) * strength, x = c * (1 - Math.abs((hue % 2) - 1)), m = next - c / 2
  const [red, green, blue] = hue < 1 ? [c, x, 0] : hue < 2 ? [x, c, 0] : hue < 3 ? [0, c, x] : hue < 4 ? [0, x, c] : hue < 5 ? [x, 0, c] : [c, 0, x]
  return `#${[red, green, blue].map((v) => twoDigits(v + m)).join('')}`
}
export function plainColour(colour: Colour | undefined, theme: Pick<Theme, 'colours'>): string | undefined {
  if (colour === undefined || 'auto' in colour) return undefined
  if ('rgb' in colour) return colour.rgb
  if ('indexed' in colour) return indexedColours[colour.indexed]
  const own = theme.colours[colour.theme]
  return own === undefined ? undefined : colour.tint === undefined ? own : tinted(own, colour.tint)
}
