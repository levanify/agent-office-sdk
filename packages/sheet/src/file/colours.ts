import { Result } from 'effect'
import { readAs, ownData } from '@office/core'
import { element, numberAt, type Element } from '@office/ooxml'
import { Colour, FixedColour } from '../model/style.ts'
const ownColour = ownData(Colour)

export function readColour(e: Element | undefined): Colour | undefined {
  if (e === undefined) return undefined
  const { theme, rgb, indexed, auto } = e.attributes,
    tint = numberAt(e, 'tint')
  if (rgb !== undefined) {
    const fixed = readAs(FixedColour, `#${(rgb.length === 8 ? rgb.slice(2) : rgb).toUpperCase()}`)
    return Result.isSuccess(fixed) ? { rgb: fixed.success } : undefined
  }
  if (theme !== undefined)
    return ownColour({
      theme: Number(theme),
      ...(tint === undefined || tint === 0 ? {} : { tint }),
    })
  if (indexed !== undefined)
    return Number(indexed) >= 64 ? ownColour({ auto: true }) : ownColour({ indexed: Number(indexed) })
  return auto === undefined ? undefined : ownColour({ auto: true })
}
export function writeColour(name: string, colour: Colour): Element {
  if ('theme' in colour) return element(name, { theme: colour.theme, tint: colour.tint })
  if ('rgb' in colour) return element(name, { rgb: `FF${colour.rgb.replace('#', '').slice(-6).toUpperCase()}` })
  return 'indexed' in colour ? element(name, { indexed: colour.indexed }) : element(name, { auto: true })
}
