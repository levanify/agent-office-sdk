import { element, type Element } from '@office/ooxml'
import { ids, flagIn, numberIn, type OldProperties } from './ppt-properties.ts'
import { hexOf, type OldColour } from './ppt-styles.ts'

export const schemeNames = ['bg1', 'tx1', 'bg2', 'tx2', 'accent1', 'accent2', 'hlink', 'folHlink'] as const
const usualColours: readonly string[] = ['FFFFFF', '000000', '808080', '000000', 'BBE0E3', '333399', '009999', '99CC00']
export class OldInk {
  readonly #colours: readonly string[]
  readonly #theme: readonly string[]
  constructor(colours: readonly string[] | undefined, theme: readonly string[]) {
    this.#colours = colours ?? usualColours
    this.#theme = theme
  }
  readonly colour = (of: OldColour, opacity = 1): Element => {
    const shade = opacity >= 1 ? [] : [element('a:alpha', { val: Math.round(Math.max(0, opacity) * 100_000) })]
    if (of.kind === 'rgb') return element('a:srgbClr', { val: of.hex }, shade)
    const hex = this.#colours[of.index] ?? '000000',
      name = schemeNames[of.index]
    return name !== undefined && this.#theme[of.index] === hex
      ? element('a:schemeClr', { val: name }, shade)
      : element('a:srgbClr', { val: hex }, shade)
  }
  readonly solid = (of: OldColour, opacity?: number): Element => element('a:solidFill', {}, [this.colour(of, opacity)])
}
export const themeColours = (first: readonly string[] | undefined): readonly string[] => first ?? usualColours

export function drawnColour(value: number | undefined): OldColour | undefined {
  if (value === undefined) return undefined
  const kind = value >>> 24,
    red = value & 0xff
  if ((kind & 0x8) !== 0) return red < 8 ? { kind: 'scheme', index: red } : undefined
  return (kind & 0x11) !== 0 ? undefined : { kind: 'rgb', hex: hexOf(red, (value >> 8) & 0xff, (value >> 16) & 0xff) }
}
const angle = (value: number | undefined): number => {
  const degrees = (value === undefined ? 0 : (value | 0) / 65_536) % 360
  return (((90 - degrees) % 360) + 360) % 360
}
export interface FillAsked {
  readonly all: readonly OldProperties[]
  readonly ink: OldInk
  readonly usual: boolean
  readonly picture: (index: number, name: 'a:blipFill') => Element | undefined
}
export function fillOf({ all, ink, usual, picture }: FillAsked): Element | undefined {
  if (!(flagIn(all, ids.fillFlags, 0x10) ?? usual)) return element('a:noFill')
  const kind = numberIn(all, ids.fillKind) ?? 0,
    opacity = (numberIn(all, ids.fillOpacity) ?? 65_536) / 65_536,
    front: OldColour = drawnColour(numberIn(all, ids.fillColour)) ?? { kind: 'rgb', hex: 'FFFFFF' },
    back: OldColour = drawnColour(numberIn(all, ids.fillBack)) ?? { kind: 'rgb', hex: 'FFFFFF' }
  if (kind === 2 || kind === 3) {
    const at = numberIn(all, ids.fillPicture)
    return (at === undefined ? undefined : picture(at, 'a:blipFill')) ?? ink.solid(front, opacity)
  }
  if (kind >= 4 && kind <= 8) {
    const turned = Math.round(angle(numberIn(all, ids.fillAngle)) * 60_000) % 21_600_000
    return element('a:gradFill', { rotWithShape: '1' }, [
      element('a:gsLst', {}, [
        element('a:gs', { pos: 0 }, [ink.colour(front, opacity)]),
        element('a:gs', { pos: 100_000 }, [ink.colour(back, opacity)]),
      ]),
      element('a:lin', { ang: turned, scaled: '1' }),
    ])
  }
  return kind === 9 ? ink.solid({ kind: 'scheme', index: 0 }) : ink.solid(front, opacity)
}
const dashes: readonly string[] = [
  'solid',
  'sysDash',
  'sysDot',
  'sysDashDot',
  'sysDashDotDot',
  'dot',
  'dash',
  'lgDash',
  'dashDot',
  'lgDashDot',
  'lgDashDotDot',
]
const arrows: readonly string[] = ['none', 'triangle', 'stealth', 'diamond', 'oval', 'arrow']
export function lineOf(all: readonly OldProperties[], ink: OldInk, usual: boolean): Element {
  if (!(flagIn(all, ids.lineFlags, 0x8) ?? usual)) return element('a:ln', {}, [element('a:noFill')])
  const width = Math.min(20_116_800, numberIn(all, ids.lineWidth) ?? 9_525),
    dash = dashes[numberIn(all, ids.dash) ?? 0] ?? 'solid',
    end = (name: 'a:headEnd' | 'a:tailEnd', id: number): readonly Element[] => {
      const type = arrows[numberIn(all, id) ?? 0] ?? 'none'
      return type === 'none' ? [] : [element(name, { type })]
    }
  return element('a:ln', { w: width }, [
    ink.solid(drawnColour(numberIn(all, ids.lineColour)) ?? { kind: 'rgb', hex: '000000' }),
    ...(dash === 'solid' ? [] : [element('a:prstDash', { val: dash })]),
    ...end('a:headEnd', ids.startArrow),
    ...end('a:tailEnd', ids.endArrow),
  ])
}
