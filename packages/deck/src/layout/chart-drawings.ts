import type { Frame, Instruction } from '@office/draw'
import { at, child, element, elementsOf, mapElements, textOf, withChild, type Element } from '@office/ooxml'
import { toUnits } from '../model/ids.ts'
import { kindOfRelation, readReference } from '../model/relations.ts'
import { aboutShape } from '../model/shape-tree.ts'
import { drawShape } from './draw-shape.ts'
import type { PageWork } from './page-work.ts'

function fraction(point: Element | undefined, axis: string): number {
  const value = textOf(child(point, axis)).trim()
  return /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(value) ? Number(value) : Number.NaN
}

function anchored(anchor: Element, frame: Frame): Element | undefined {
  const from = child(anchor, 'cdr:from'),
    to = child(anchor, 'cdr:to'),
    left = fraction(from, 'cdr:x'),
    top = fraction(from, 'cdr:y'),
    right = fraction(to, 'cdr:x'),
    bottom = fraction(to, 'cdr:y')
  if (!(left >= 0 && right >= left && right <= 1 && top >= 0 && bottom >= top && bottom <= 1)) return undefined
  const shape = child(anchor, 'cdr:sp') ?? child(anchor, 'cdr:cxnSp')
  if (shape === undefined || child(shape, 'cdr:spPr') === undefined) return undefined
  const transform = element('a:xfrm', at(shape, 'cdr:spPr', 'a:xfrm')?.attributes ?? {}, [
    element('a:off', { x: toUnits(left * frame.width), y: toUnits(top * frame.height) }),
    element('a:ext', { cx: toUnits((right - left) * frame.width), cy: toUnits((bottom - top) * frame.height) }),
  ])
  return mapElements(shape, (node) => {
    if (!node.name.startsWith('cdr:')) return node
    const renamed = { ...node, name: 'p:' + node.name.slice(4) }
    return node.name === 'cdr:spPr'
      ? withChild(renamed, transform, ['a:xfrm', 'a:prstGeom', 'a:custGeom', 'a:noFill', 'a:solidFill', 'a:ln'])
      : renamed
  })
}

export function chartDrawings(chart: Element | undefined, frame: Frame, of: string, work: PageWork) {
  const link = readReference(child(chart, 'c:userShapes')?.attributes['r:id'])
  if (link === undefined || link.external || kindOfRelation(link.type) !== 'chartUserShapes') return undefined
  const part = work.deck.tree(link.target)
  if (part?.name !== 'c:userShapes') return undefined
  const instructions: Instruction[] = [],
    notes = new Set<string>()
  for (const anchor of elementsOf(part)) {
    if (anchor.name !== 'cdr:relSizeAnchor') {
      notes.add('Unsupported chart drawing anchor ' + anchor.name)
      continue
    }
    const shape = anchored(anchor, frame)
    if (shape === undefined) {
      notes.add('A chart drawing has an invalid anchor or unsupported object and is omitted')
      continue
    }
    const hidden = aboutShape(shape)?.attributes['hidden']
    if (hidden === '1' || hidden === 'true') continue
    const drawn = drawShape({ shape, groups: [], of }, work)
    if (drawn === undefined) notes.add('A chart drawing could not be positioned')
    else instructions.push(...drawn.instructions)
  }
  return { instructions, notExact: [...notes] }
}
