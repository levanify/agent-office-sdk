import { Schema } from 'effect'
import { taking } from '@office/core'
import { at, child, element, elementsOf, numberAt, shareAt, withChild, without, type Element } from '@office/ooxml'
import { inkIn, type Ink, type Palette } from './colour.ts'
import { toUnits } from './ids.ts'
import { order } from './order.data.ts'
import { ColourInput, colourElement } from './style-input.ts'

const clear = Schema.Literal('none')
export const PictureEffects = taking({
  glow: Schema.optional(
    Schema.Union([
      clear,
      taking({
        radius: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(100)),
        colour: ColourInput,
      }),
    ]).annotate({ description: 'Picture halo with a radius in points, or none' }),
  ),
  reflection: Schema.optional(
    Schema.Union([
      clear,
      taking({
        distance: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(100)),
        opacity: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1)),
        length: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0.01), Schema.isLessThanOrEqualTo(1)),
      }),
    ]).annotate({ description: 'Reflect below picture. Distance in points, length as fraction of height.' }),
  ),
  filter: Schema.optional(
    Schema.Literals(['none', 'grayscale', 'blackWhite', 'sepia']).annotate({
      description: 'Apply one picture colour treatment or remove it',
    }),
  ),
})
export type PictureEffects = typeof PictureEffects.Type
export interface PictureTreatments {
  readonly glow?: Ink & { readonly radius: number }
  readonly reflection?: Exclude<PictureEffects['reflection'], undefined | 'none'>
  readonly filter?: Exclude<PictureEffects['filter'], undefined | 'none'>
}
const bottom = {
  blurRad: '0',
  stPos: '0',
  endA: '0',
  dir: '5400000',
  fadeDir: '5400000',
  sx: '100000',
  sy: '-100000',
  kx: '0',
  ky: '0',
  algn: 'bl',
  rotWithShape: '1',
} as const
const tones = ['#40230F', '#FFEBC3'] as const
const filters = ['a:grayscl', 'a:biLevel', 'a:duotone'] as const
const listOrder = [
  'a:blur',
  'a:fillOverlay',
  'a:glow',
  'a:innerShdw',
  'a:outerShdw',
  'a:prstShdw',
  'a:reflection',
  'a:softEdge',
] as const
function matchedFilter(blip: Element | undefined): PictureTreatments['filter'] | 'other' {
  if (blip === undefined) return undefined
  const [effect, ...others] = elementsOf(blip).filter((item) => filters.some((name) => name === item.name))
  if (effect === undefined) return undefined
  if (others.length > 0) return 'other'
  if (effect.name === 'a:grayscl') return 'grayscale'
  if (effect.name === 'a:biLevel') return shareAt(effect, 'thresh') === 0.5 ? 'blackWhite' : 'other'
  const colours = elementsOf(effect)
  return colours.length === 2 &&
    colours.every(
      (item, i) =>
        item.name === 'a:srgbClr' &&
        item.children.length === 0 &&
        '#' + item.attributes['val']?.toUpperCase() === tones[i],
    )
    ? 'sepia'
    : 'other'
}
function reflectionOf(node: Element): PictureTreatments['reflection'] {
  if (!Object.entries(bottom).every(([key, value]) => node.attributes[key] === value)) return undefined
  const distance = (numberAt(node, 'dist') ?? -1) / 12700,
    opacity = shareAt(node, 'stA') ?? -1,
    length = shareAt(node, 'endPos') ?? -1
  return distance >= 0 && distance <= 100 && opacity >= 0 && opacity <= 1 && length >= 0.01 && length <= 1
    ? { distance, opacity, length }
    : undefined
}
const radiusOf = (node: Element | undefined): number => (numberAt(node, 'rad') ?? 0) / 12700
export function pictureTreatments(shape: Element, palette: Palette): PictureTreatments {
  const list = at(shape, 'p:spPr', 'a:effectLst'),
    glow = child(list, 'a:glow'),
    radius = radiusOf(glow)
  const ink = inkIn(glow, palette),
    mirror = child(list, 'a:reflection')
  const reflection = mirror === undefined ? undefined : reflectionOf(mirror)
  const filter = matchedFilter(at(shape, 'p:blipFill', 'a:blip'))
  return {
    ...(radius >= 1 && radius <= 100 && ink !== undefined ? { glow: { radius, ...ink } } : {}),
    ...(reflection === undefined ? {} : { reflection }),
    ...(filter === undefined || filter === 'other' ? {} : { filter }),
  }
}
export function conflictingEffect(shape: Element, look: PictureEffects, shadow: boolean): boolean {
  const settings = child(shape, 'p:spPr'),
    list = child(settings, 'a:effectLst')
  if (
    (shadow || look.glow !== undefined || look.reflection !== undefined) &&
    child(settings, 'a:effectDag') !== undefined
  )
    return true
  const reflection = child(list, 'a:reflection')
  if (look.reflection !== undefined && reflection !== undefined && reflectionOf(reflection) === undefined) return true
  const glow = child(list, 'a:glow')
  if (look.glow !== undefined && glow !== undefined && (radiusOf(glow) < 1 || radiusOf(glow) > 100)) return true
  const image = at(shape, 'p:blipFill', 'a:blip')
  return look.filter !== undefined && (image === undefined || matchedFilter(image) === 'other')
}
export function withPictureEffects(settings: Element, look: PictureEffects): Element {
  if (settings.name !== 'p:spPr' || (look.glow === undefined && look.reflection === undefined)) return settings
  let list = child(settings, 'a:effectLst') ?? element('a:effectLst')
  if (look.glow !== undefined)
    list =
      look.glow === 'none'
        ? without(list, 'a:glow')
        : withChild(
            list,
            element('a:glow', { rad: toUnits(look.glow.radius) }, [colourElement(look.glow.colour)]),
            listOrder,
          )
  const mirror = look.reflection
  if (mirror !== undefined)
    list =
      mirror === 'none'
        ? without(list, 'a:reflection')
        : withChild(
            list,
            element('a:reflection', {
              ...bottom,
              dist: toUnits(mirror.distance),
              stA: Math.round(mirror.opacity * 100000),
              endPos: Math.round(mirror.length * 100000),
            }),
            listOrder,
          )
  return withChild(settings, list, order.shapeLook)
}
export function withPictureFilter(
  fill: Element,
  blip: Element,
  filter: NonNullable<PictureEffects['filter']>,
): Element {
  const clean = without(blip, ...filters)
  const change =
    filter === 'grayscale'
      ? element('a:grayscl')
      : filter === 'blackWhite'
        ? element('a:biLevel', { thresh: 50000 })
        : filter === 'sepia'
          ? element('a:duotone', {}, tones.map(colourElement))
          : undefined
  return withChild(
    fill,
    change === undefined ? clean : withChild(clean, change, [...filters, 'a:extLst']),
    order.pictureFill,
  )
}
