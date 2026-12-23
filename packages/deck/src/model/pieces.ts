import { child, elementsOf, isElement, withChildren, element, type Element } from '@office/ooxml'
import { cellPlace } from './cells.ts'
import { order } from './order.data.ts'
import { listedNumbers, withListedNumbers } from './reading-order.ts'
import type { CellPlace } from './address.ts'
import { onEachChoice, shownChoice } from './shape-tree.ts'
import { changeTable, tableIn } from './table-ids.ts'

export const shapePieces = ['text', 'position', 'look', 'about', 'picture', 'table', 'cell', 'all'] as const
export type ShapePiece = (typeof shapePieces)[number]
export const slidePieces = ['background', 'shown', 'timing', 'transition', 'colours', 'name', 'reading'] as const
export type SlidePiece = (typeof slidePieces)[number]

const wrap = (
  nodes: readonly (Element | undefined)[],
  attributes: Readonly<Record<string, string | undefined>> = {},
): Element => element('piece', attributes, nodes)
const isAbout = (e: Element): boolean => e.name.startsWith('p:nv') && e.name.endsWith('Pr')
const lookName = (shape: Element): 'p:spPr' | 'p:grpSpPr' => (shape.name === 'p:grpSp' ? 'p:grpSpPr' : 'p:spPr')
const orderOf = (shape: Element): readonly string[] =>
  shape.name === 'p:sp'
    ? order.shape
    : shape.name === 'p:pic'
      ? order.picture
      : shape.name === 'p:cxnSp'
        ? order.connector
        : shape.name === 'p:grpSp'
          ? order.group
          : order.frame

export function replaced(
  parent: Element,
  names: readonly string[],
  next: readonly Element[],
  sequence: readonly string[],
): Element {
  const kept = parent.children.filter((c) => !isElement(c) || !names.includes(c.name))
  const rank = Math.min(...names.map((n) => sequence.indexOf(n)))
  const spot = kept.findIndex((c) => isElement(c) && sequence.indexOf(c.name) > rank)
  return withChildren(parent, spot < 0 ? [...kept, ...next] : [...kept.slice(0, spot), ...next, ...kept.slice(spot)])
}

const shared: ReadonlySet<ShapePiece> = new Set<ShapePiece>(['position', 'about'])
export function readPiece(whole: Element, piece: ShapePiece, cell?: CellPlace): Element {
  const shape = shared.has(piece) ? (shownChoice(whole) ?? whole) : whole
  switch (piece) {
    case 'all':
      return wrap([shape])
    case 'text':
      return wrap([child(shape, 'p:txBody')])
    case 'position':
      return wrap([
        shape.name === 'p:graphicFrame' ? child(shape, 'p:xfrm') : child(child(shape, lookName(shape)), 'a:xfrm'),
      ])
    case 'look': {
      const look = child(shape, lookName(shape))
      return wrap([
        look === undefined
          ? undefined
          : withChildren(
              look,
              look.children.filter((c) => !isElement(c) || c.name !== 'a:xfrm'),
            ),
        child(shape, 'p:style'),
      ])
    }
    case 'about':
      return wrap([elementsOf(shape).find(isAbout)])
    case 'picture':
      return wrap([child(shape, 'p:blipFill')])
    case 'table':
      return wrap([tableIn(shape)])
    case 'cell': {
      const table = tableIn(shape),
        place = table === undefined || cell === undefined ? undefined : cellPlace(table, cell)
      return wrap([place?.element])
    }
  }
}
const withItsName = (before: Element, next: Element): Element =>
  before.name === next.name
    ? next
    : withChildren(
        before,
        before.children.map((c) => (isElement(c) && c.name === 'p:cNvPr' ? (child(next, 'p:cNvPr') ?? c) : c)),
      )
export const putPiece = (whole: Element, piece: ShapePiece, next: Element, cell?: CellPlace): Element =>
  shared.has(piece)
    ? onEachChoice(whole, (shape) => putInto(shape, piece, next, cell))
    : putInto(whole, piece, next, cell)
function putInto(shape: Element, piece: ShapePiece, next: Element, cell?: CellPlace): Element {
  const given = elementsOf(next),
    [first] = given
  switch (piece) {
    case 'all':
      return first ?? shape
    case 'text':
      return replaced(shape, ['p:txBody'], given, orderOf(shape))
    case 'position': {
      if (shape.name === 'p:graphicFrame')
        return replaced(
          shape,
          ['p:xfrm'],
          given.map((e) => ({ ...e, name: 'p:xfrm' })),
          orderOf(shape),
        )
      const name = lookName(shape),
        look = child(shape, name) ?? element(name)
      return replaced(
        shape,
        [name],
        [
          replaced(
            look,
            ['a:xfrm'],
            given.map((e) => ({ ...e, name: 'a:xfrm' })),
            order.shapeLook,
          ),
        ],
        orderOf(shape),
      )
    }
    case 'look': {
      const name = lookName(shape),
        place = child(child(shape, name), 'a:xfrm'),
        look = given.find((e) => e.name === name) ?? element(name)
      const whole = place === undefined ? look : withChildren(look, [place, ...look.children])
      return replaced(
        replaced(
          shape,
          ['p:style'],
          given.filter((e) => e.name === 'p:style'),
          orderOf(shape),
        ),
        [name],
        [whole],
        orderOf(shape),
      )
    }
    case 'about':
      return first === undefined
        ? shape
        : withChildren(
            shape,
            shape.children.map((c) => (isElement(c) && isAbout(c) ? withItsName(c, first) : c)),
          )
    case 'picture':
      return replaced(shape, ['p:blipFill'], given, orderOf(shape))
    case 'table':
      return first === undefined ? shape : changeTable(shape, () => first)
    case 'cell':
      return first === undefined || cell === undefined
        ? shape
        : changeTable(shape, (table) => {
            const place = cellPlace(table, cell)
            return place === undefined
              ? table
              : withChildren(
                  table,
                  table.children.map((r) =>
                    r !== place.row
                      ? r
                      : withChildren(
                          place.row,
                          place.row.children.map((c) => (c === place.element ? first : c)),
                        ),
                  ),
                )
          })
  }
}

export function readSlidePiece(slide: Element, piece: SlidePiece): Element {
  switch (piece) {
    case 'background':
      return wrap([child(child(slide, 'p:cSld'), 'p:bg')])
    case 'shown':
      return wrap([], { show: slide.attributes['show'] })
    case 'name':
      return wrap([], { name: child(slide, 'p:cSld')?.attributes['name'] })
    case 'timing':
      return wrap([child(slide, 'p:timing')])
    case 'reading':
      return wrap([], { shapes: listedNumbers(slide) })
    case 'colours':
      return wrap([child(slide, 'p:clrMapOvr')])
    case 'transition':
      return wrap(elementsOf(slide).filter(isTransition))
  }
}
const isTransition = (e: Element): boolean =>
  e.name === 'p:transition' ||
  (e.name === 'mc:AlternateContent' && elementsOf(e).some((c) => elementsOf(c).some((t) => t.name === 'p:transition')))
const withAttribute = (e: Element, name: string, value: string | undefined): Element => {
  const { [name]: _before, ...rest } = e.attributes
  return {
    ...e,
    attributes:
      value === undefined
        ? rest
        : name in e.attributes
          ? { ...e.attributes, [name]: value }
          : { ...rest, [name]: value },
  }
}
export function putSlidePiece(slide: Element, piece: SlidePiece, next: Element): Element {
  const given = elementsOf(next),
    content = (change: (c: Element) => Element): Element =>
      withChildren(
        slide,
        slide.children.map((c) => (isElement(c) && c.name === 'p:cSld' ? change(c) : c)),
      )
  switch (piece) {
    case 'background':
      return content((c) => replaced(c, ['p:bg'], given, order.slideContent))
    case 'shown':
      return withAttribute(slide, 'show', next.attributes['show'])
    case 'name':
      return content((c) => withAttribute(c, 'name', next.attributes['name']))
    case 'timing':
      return replaced(slide, ['p:timing'], given, order.slide)
    case 'reading':
      return withListedNumbers(slide, next.attributes['shapes'])
    case 'colours':
      return replaced(slide, ['p:clrMapOvr'], given, order.slide)
    case 'transition': {
      const without = withChildren(
        slide,
        slide.children.filter((c) => !isElement(c) || !isTransition(c)),
      )
      const spot = without.children.findIndex((c) => isElement(c) && (c.name === 'p:timing' || c.name === 'p:extLst'))
      return withChildren(
        without,
        spot < 0
          ? [...without.children, ...given]
          : [...without.children.slice(0, spot), ...given, ...without.children.slice(spot)],
      )
    }
  }
}
