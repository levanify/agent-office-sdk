import { element, numberAt, type Element } from '@office/ooxml'
import { Colour, FixedColour } from '../model/style.ts'

export function readColour(e: Element | undefined): Colour | undefined {
  if (e === undefined) return undefined
  const { theme, rgb, indexed, auto } = e.attributes, tint = numberAt(e, 'tint')
  if (rgb !== undefined) { const fixed = FixedColour.safeParse(`#${(rgb.length === 8 ? rgb.slice(2) : rgb).toUpperCase()}`); return fixed.success ? { rgb: fixed.data } : undefined }
  if (theme !== undefined) return Colour.parse({ theme: Number(theme), ...(tint === undefined || tint === 0 ? {} : { tint }) })
  if (indexed !== undefined) return Number(indexed) >= 64 ? Colour.parse({ auto: true }) : Colour.parse({ indexed: Number(indexed) })
  return auto === undefined ? undefined : Colour.parse({ auto: true })
}
export function writeColour(name: string, colour: Colour): Element {
  if ('theme' in colour) return element(name, { theme: colour.theme, tint: colour.tint })
  if ('rgb' in colour) return element(name, { rgb: `FF${colour.rgb.replace('#', '').slice(-6).toUpperCase()}` })
  return 'indexed' in colour ? element(name, { indexed: colour.indexed }) : element(name, { auto: true })
}
