import { isEmptyPicture, mayOpen } from '@office/draw'
import { child, elementsOf, everyElement, textOf, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { emuPerPoint, lengthOf, wholeOf } from '../model/tree.ts'
import { boxesIn } from '../word97/writing/pictures-in-runs.ts'
import type { StoryPicture } from './story-parts.ts'

export const uncutPicture = 'A cropped or unreadable picture could not be shown here, so its place is empty.'
const pictureTypes: ReadonlySet<string> = new Set(['image/png', 'image/jpeg', 'image/gif']),
  oldShapes: ReadonlySet<string> = new Set([
    'v:shape',
    'v:rect',
    'v:oval',
    'v:line',
    'v:roundrect',
    'v:polyline',
    'v:arc',
    'v:curve',
  ]),
  effects: ReadonlySet<string> = new Set([
    'a:alphaModFix',
    'a:biLevel',
    'a:blur',
    'a:clrChange',
    'a:clrRepl',
    'a:duotone',
    'a:fillOverlay',
    'a:grayscl',
    'a:hsl',
    'a:lum',
    'a:tint',
  ])
const firstNamed = (e: Element | undefined, name: string): Element | undefined => {
  if (e !== undefined) for (const inside of everyElement(e)) if (inside.name === name) return inside
  return undefined
}
function* outsideBoxes(e: Element): Generator<Element> {
  yield e
  for (const inside of elementsOf(e)) if (inside.name !== 'w:txbxContent') yield* outsideBoxes(inside)
}
function isDecorated(picture: Element): boolean {
  const look = child(picture, 'pic:spPr'),
    turned = child(look, 'a:xfrm')?.attributes ?? {},
    line = child(look, 'a:ln'),
    effectList = child(look, 'a:effectLst'),
    shape = child(look, 'a:prstGeom')?.attributes['prst'] ?? 'rect',
    blip = firstNamed(picture, 'a:blip')
  return (
    ['rot', 'flipH', 'flipV'].some((name) => !['0', 'false', undefined].includes(turned[name])) ||
    (line !== undefined && elementsOf(line).length > 0 && child(line, 'a:noFill') === undefined) ||
    shape !== 'rect' ||
    child(look, 'a:custGeom') !== undefined ||
    (effectList !== undefined && elementsOf(effectList).length > 0) ||
    (blip !== undefined && elementsOf(blip).some((e) => effects.has(e.name))) ||
    Object.values(firstNamed(picture, 'a:srcRect')?.attributes ?? {}).some((side) => Number.parseFloat(side) !== 0)
  )
}
export interface PictureHost {
  readonly doc: DocReader
  readonly note: (text: string) => void
}
export interface DrawnObject {
  readonly pieces: readonly (StoryPicture | string)[]
  readonly boxes: readonly Element[]
}
interface Place {
  readonly width: number
  readonly height: number
  readonly description: string
  readonly link: string | undefined
}
const sizeOf = (e: Element | undefined, name: string): number =>
  Math.max(1, (wholeOf(e?.attributes[name]) ?? 0) / emuPerPoint)

export function readObject(
  node: Element,
  path: string,
  link: string | undefined,
  { doc, note }: PictureHost,
): DrawnObject {
  if (node.name.startsWith('m:')) {
    note('Equations were turned into plain text.')
    return { pieces: [textOf(node)], boxes: [] }
  }
  const all = [...outsideBoxes(node)],
    boxes = boxesIn(node),
    pictures = all.filter((e) => e.name === 'pic:pic'),
    old = all.filter((e) => oldShapes.has(e.name))
  const stored = (relation: string | undefined, place: Place): readonly StoryPicture[] => {
    const target = doc.relation(path, relation),
      media = target === undefined || target.external ? undefined : doc.media(target.target)
    if (target === undefined || media === undefined || !pictureTypes.has(media.type)) {
      note('Pictures other than PNG, JPEG and GIF were left out.')
      return []
    }
    if (isEmptyPicture(media.bytes)) note(uncutPicture)
    return [{ kind: 'picture', path: target.target, type: media.type, bytes: media.bytes, ...place }]
  }
  const about = firstNamed(node, 'wp:docPr'),
    extent = firstNamed(node, 'wp:extent'),
    clicked = doc.relation(path, child(about, 'a:hlinkClick')?.attributes['r:id'])?.target,
    opens = link ?? (clicked !== undefined && mayOpen(clicked) ? clicked : undefined)
  const drawn = pictures.flatMap((picture) => {
    const isAlone = pictures.length === 1 && boxes.length === 0,
      size = isAlone ? extent : (firstNamed(child(picture, 'pic:spPr'), 'a:ext') ?? extent)
    if (isDecorated(picture)) note('Picture frames, turns, shapes and effects were left out.')
    return stored(firstNamed(picture, 'a:blip')?.attributes['r:embed'], {
      width: sizeOf(size, 'cx'),
      height: sizeOf(size, 'cy'),
      description: about?.attributes['descr'] ?? '',
      link: opens,
    })
  })
  const imaged = old.flatMap((shape) => {
    const image = child(shape, 'v:imagedata'),
      style = shape.attributes['style'] ?? ''
    if (image === undefined) return []
    const size = (name: string): number => {
      const said = new RegExp(`(?:^|;)\\s*${name}\\s*:\\s*([^;]+)`).exec(style)?.[1]
      return Math.max(1, lengthOf(said) ?? 72)
    }
    return stored(image.attributes['r:id'], {
      width: size('width'),
      height: size('height'),
      description: shape.attributes['alt'] ?? '',
      link,
    })
  })
  const isFloating =
    firstNamed(node, 'wp:anchor') !== undefined ||
    old.some((shape) => /position\s*:\s*absolute/.test(shape.attributes['style'] ?? ''))
  if (isFloating && drawn.length + imaged.length > 0) note('Floating pictures were placed in their line of text.')
  if (boxes.length > 0) note('Text boxes were placed after their paragraph.')
  const isBare = (e: Element): boolean =>
    e.name === 'wps:wsp' || oldShapes.has(e.name)
      ? child(e, 'v:imagedata') === undefined && boxesIn(e).length === 0
      : /^(?:c|cx|dgm):/.test(e.name)
  if (all.some(isBare) || pictures.length + boxes.length + old.length === 0)
    note('Charts, drawings and embedded objects were left out.')
  return { pieces: [...drawn, ...imaged], boxes }
}
