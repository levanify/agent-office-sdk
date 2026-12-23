import {
  child,
  element,
  elementsOf,
  isElement,
  shareAt,
  withAttributes,
  withChild,
  withChildren,
  type Element,
} from '@office/ooxml'
import { order } from './order.data.ts'
import { turnedPoint, type Box, type ShapePosition } from './position.ts'
import { idsUsed, referenceTo, relationTypes } from './relations.ts'

export const svgUri = '{96DAC541-7B7A-43D3-8B79-37D633B846F1}'
function svgExtension(path: string): Element {
  const svg = element('asvg:svgBlip', {
    'xmlns:asvg': 'http://schemas.microsoft.com/office/drawing/2016/SVG/main',
    'r:embed': referenceTo(relationTypes.image, path),
  })
  return element('a:ext', { uri: svgUri }, [svg])
}

export const blip = (path: string, svg?: string): Element =>
  element('a:blip', { 'r:embed': referenceTo(relationTypes.image, path) }, [
    svg === undefined ? undefined : element('a:extLst', {}, [svgExtension(svg)]),
  ])
export const stretchedPicture = (name: 'a:blipFill' | 'p:blipFill', path: string, svg?: string): Element =>
  element(name, name === 'a:blipFill' ? { dpi: 0, rotWithShape: '1' } : {}, [
    blip(path, svg),
    ...(name === 'a:blipFill' ? [element('a:srcRect')] : []),
    element('a:stretch', {}, [element('a:fillRect')]),
  ])

export interface Crop {
  readonly left: number
  readonly top: number
  readonly right: number
  readonly bottom: number
}
export const noCrop: Crop = { left: 0, top: 0, right: 0, bottom: 0 } as const
export function cropOf(fill: Element | undefined): Crop {
  const e = child(fill, 'a:srcRect'),
    part = (name: string): number => shareAt(e, name) ?? 0
  return { left: part('l'), top: part('t'), right: part('r'), bottom: part('b') }
}
export function withCrop(fill: Element, crop: Crop): Element {
  const part = (value: number): string | undefined =>
    Math.round(value * 100_000) === 0 ? undefined : String(Math.round(value * 100_000))
  return withChild(
    fill,
    element('a:srcRect', { l: part(crop.left), t: part(crop.top), r: part(crop.right), b: part(crop.bottom) }),
    order.pictureFill,
  )
}
export function croppedFrame(now: ShapePosition, before: Crop, after: Crop): ShapePosition {
  const width = now.width / (1 - before.left - before.right),
    height = now.height / (1 - before.top - before.bottom)
  const left = now.flipH ? after.right - before.right : after.left - before.left,
    top = now.flipV ? after.bottom - before.bottom : after.top - before.top
  const next = { width: width * (1 - after.left - after.right), height: height * (1 - after.top - after.bottom) }
  const mx = now.x + now.width / 2,
    my = now.y + now.height / 2,
    [cx, cy] = turnedPoint(
      now.x + left * width + next.width / 2,
      now.y + top * height + next.height / 2,
      mx,
      my,
      now.rotation,
    )
  return { ...now, ...next, x: cx - next.width / 2, y: cy - next.height / 2 }
}
export function intoBox(
  size: { readonly width: number; readonly height: number },
  box: Box,
  fills: boolean,
): { readonly frame: Box; readonly crop: Crop } {
  const across = box.width / size.width,
    down = box.height / size.height,
    by = fills ? Math.max(across, down) : Math.min(across, down),
    width = size.width * by,
    height = size.height * by
  if (!fills)
    return {
      frame: { x: box.x + (box.width - width) / 2, y: box.y + (box.height - height) / 2, width, height },
      crop: noCrop,
    }
  const side = (1 - box.width / width) / 2,
    edge = (1 - box.height / height) / 2
  return {
    frame: { x: box.x, y: box.y, width: box.width, height: box.height },
    crop: { left: side, right: side, top: edge, bottom: edge },
  }
}
export const withPlaceholder = (picture: Element, ph: Element): Element =>
  withChildren(
    picture,
    picture.children.map((c) => {
      if (!isElement(c) || c.name !== 'p:nvPicPr') return c
      return withChildren(
        c,
        c.children.map((d) =>
          !isElement(d)
            ? d
            : d.name === 'p:nvPr'
              ? withChildren(d, [ph, ...d.children])
              : d.name === 'p:cNvPicPr'
                ? withChildren(d, [element('a:picLocks', { noGrp: '1', noChangeAspect: '1' })])
                : d,
        ),
      )
    }),
  )
export function withOtherPicture(fill: Element, path: string, svg?: string): Element | undefined {
  const before = child(fill, 'a:blip')
  if (before === undefined) return undefined
  const effects = elementsOf(before).filter((item) => item.name !== 'a:extLst')
  const prior = child(before, 'a:extLst') ?? element('a:extLst')
  const retained = elementsOf(prior).filter((item) => item.attributes['uri']?.toUpperCase() !== svgUri)
  const extensions = svg === undefined ? retained : [...retained, svgExtension(svg)]
  if ([...effects, ...retained].some((effect) => idsUsed(effect).size > 0)) return undefined
  const image = withAttributes(before, { 'r:embed': referenceTo(relationTypes.image, path), 'r:link': undefined })
  const next = withChildren(image, extensions.length === 0 ? effects : [...effects, withChildren(prior, extensions)])
  return withChild(fill, next, order.pictureFill)
}
export const pictureOf = (fill: Element | undefined): string | undefined => child(fill, 'a:blip')?.attributes['r:embed']
