import { isRefusal } from '@office/core'
import { child, element, elementsOf, withChildren, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import type { DocReader } from './doc.ts'
import { turnedBy } from './drawing-place.ts'
import { emu } from './picture-drawing.ts'
import { drawingAt, cropOf } from './picture-tree.ts'

export const Wrap = Schema.Literals(['inline', 'square', 'topBottom', 'front', 'behind']).annotate({
  description:
    'Keep the picture in text, wrap beside it or above and below, or float over or behind text. Changing wrap keeps the paragraph and resets page offsets.',
})
type Wrap = typeof Wrap.Type
export function pictureWrap(drawing: Element): Wrap | 'tight' | 'through' {
  const anchor = child(drawing, 'wp:anchor')
  if (anchor === undefined) return 'inline'
  if (child(anchor, 'wp:wrapSquare')) return 'square'
  if (child(anchor, 'wp:wrapTopAndBottom')) return 'topBottom'
  if (child(anchor, 'wp:wrapTight')) return 'tight'
  if (child(anchor, 'wp:wrapThrough')) return 'through'
  return ['1', 'true'].includes(anchor.attributes['behindDoc'] ?? '') ? 'behind' : 'front'
}
export function pictureLayout(doc: DocReader, address: string) {
  const at = drawingAt(doc, address)
  if (isRefusal(at) || at.picture === undefined || at.box.width <= 0 || at.box.height <= 0) return undefined
  const crop = cropOf(at.picture)
  if (crop === undefined) return undefined
  return {
    paragraph: at.id,
    ...at.box,
    rotation: turnedBy(at.drawing, {}).rotation,
    crop,
    wrap: pictureWrap(at.drawing),
  }
}
const position = (axis: 'H' | 'V', relativeFrom: string) =>
  element('wp:position' + axis, { relativeFrom }, [element('wp:posOffset', {}, ['0'])])
export function withWrap(drawing: Element, wrap: Wrap): Element | undefined {
  const frame = elementsOf(drawing)[0]
  if (frame === undefined || (frame.name !== 'wp:inline' && frame.name !== 'wp:anchor')) return undefined
  const outside = child(frame, 'wp:extent'),
    graphic = child(frame, 'a:graphic'),
    name = child(frame, 'wp:docPr')
  if (outside === undefined || graphic === undefined || name === undefined) return undefined
  const start = [outside, child(frame, 'wp:effectExtent')]
  const end = [name, child(frame, 'wp:cNvGraphicFramePr'), graphic]
  const extra = elementsOf(frame).filter(
    (e) =>
      ![...start, ...end].includes(e) &&
      !/^wp:(simplePos|position[HV]|wrap(None|Square|TopAndBottom|Through|Tight))$/.test(e.name),
  )
  if (extra.length > 0) return undefined
  const kept = Object.fromEntries(Object.entries(frame.attributes).filter(([key]) => key.includes(':')))
  if (wrap === 'inline')
    return withChildren(drawing, [
      element('wp:inline', { ...kept, distT: 0, distB: 0, distL: 0, distR: 0 }, [...start, ...end]),
    ])
  const flow =
    wrap === 'square'
      ? element('wp:wrapSquare', { wrapText: 'bothSides' })
      : element(wrap === 'topBottom' ? 'wp:wrapTopAndBottom' : 'wp:wrapNone')
  const anchor = element(
    'wp:anchor',
    {
      ...kept,
      distT: 0,
      distB: emu(4),
      distL: emu(6),
      distR: emu(6),
      simplePos: 0,
      relativeHeight: frame.attributes['relativeHeight'] ?? 0,
      behindDoc: wrap === 'behind' ? 1 : 0,
      locked: 0,
      layoutInCell: 1,
      allowOverlap: 1,
    },
    [
      element('wp:simplePos', { x: 0, y: 0 }),
      position('H', 'column'),
      position('V', 'paragraph'),
      ...start,
      flow,
      ...end,
    ],
  )
  return withChildren(drawing, [anchor])
}
