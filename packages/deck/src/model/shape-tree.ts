import { Result } from 'effect'
import { readAs } from '@office/core'
import {
  at,
  bytesOfText,
  child,
  element,
  elementsOf,
  everyElement,
  isElement,
  withAttributes,
  type Element,
} from '@office/ooxml'
import { contentMark } from './encoding.ts'
import { ShapeId } from './ids.ts'
import { restoreFloor } from './font-floor.ts'
import { ownId } from './names.ts'
import { spotBetween } from './spot-between.ts'
import { withTableIds, type KnownTable } from './table-ids.ts'

const shapeNames: readonly string[] = [
  'p:sp',
  'p:grpSp',
  'p:graphicFrame',
  'p:cxnSp',
  'p:pic',
  'p:contentPart',
  'mc:AlternateContent',
]
const understood: readonly string[] = ['a14', 'p14', 'p15', 'a16', 'wps', 'wpg', 'cx1', 'cx2']
export const isShape = (e: Element): boolean => shapeNames.includes(e.name)

export function shownChoice(e: Element): Element | undefined {
  if (e.name !== 'mc:AlternateContent') return e
  const choice = elementsOf(e).find(
    (c) =>
      c.name === 'mc:Choice' &&
      (c.attributes['Requires'] ?? '').split(' ').every((needs) => understood.includes(needs)),
  )
  const inside = [choice, child(e, 'mc:Fallback')].flatMap((c) =>
    c === undefined ? [] : elementsOf(c).filter(isShape),
  )
  return inside.find((c) => c.name !== 'p:contentPart') ?? inside[0]
}
export const onEachChoice = (e: Element, change: (shape: Element) => Element): Element =>
  e.name !== 'mc:AlternateContent'
    ? change(e)
    : {
        ...e,
        children: e.children.map((c) =>
          isElement(c)
            ? {
                ...c,
                children: c.children.map((inside) => (isElement(inside) && isShape(inside) ? change(inside) : inside)),
              }
            : c,
        ),
      }
export const aboutShape = (e: Element): Element | undefined => {
  const any =
    e.name === 'mc:AlternateContent'
      ? elementsOf(e)
          .flatMap((c) => elementsOf(c))
          .find(isShape)
      : e
  return any === undefined
    ? undefined
    : child(
        elementsOf(any).find((c) => c.name.endsWith('Pr') && c.name.startsWith('p:nv')),
        'p:cNvPr',
      )
}
export const numberOfShape = (e: Element): string => aboutShape(e)?.attributes['id'] ?? ''
export const idOfShape = (e: Element): ShapeId | undefined => {
  const id = readAs(ShapeId, e.attributes[ownId])
  return Result.isSuccess(id) ? id.success : undefined
}

export const treeRoot = (slide: Element | undefined): Element | undefined => at(slide, 'p:cSld', 'p:spTree')
export const shapeElements = (parent: Element | undefined): readonly Element[] =>
  parent === undefined ? [] : elementsOf(parent).filter(isShape)

export function withShapeIds(
  slide: Element,
  seed: string,
  known: ReadonlyMap<string, readonly string[]> = new Map(),
  tables: ReadonlyMap<string, KnownTable> = new Map(),
  floors: ReadonlyMap<string, number> = new Map(),
): Element {
  const used = new Set<string>(),
    times = new Map<string, number>()
  const name = (e: Element): Element => {
    const digits = numberOfShape(e).replace(/[^0-9A-Za-z]/g, ''),
      number = digits === '' ? '0' : digits
    const before = times.get(number) ?? 0
    times.set(number, before + 1)
    let id = known.get(number)?.[before] ?? `s_${seed}n${number}`
    for (let again = 2; used.has(id); again++) id = `s_${seed}n${number}b${again}`
    used.add(id)
    const inner =
      e.name === 'p:grpSp' ? { ...e, children: e.children.map((c) => (isElement(c) && isShape(c) ? name(c) : c)) } : e
    return withAttributes(restoreFloor(withTableIds(inner, tables.get(number)), floors.get(id)), { [ownId]: id })
  }
  return mapTree(slide, (tree) => ({
    ...tree,
    children: tree.children.map((c) => (isElement(c) && isShape(c) ? name(c) : c)),
  }))
}
export function mapTree(slide: Element, change: (tree: Element) => Element): Element {
  return {
    ...slide,
    children: slide.children.map((c) =>
      !isElement(c) || c.name !== 'p:cSld'
        ? c
        : { ...c, children: c.children.map((t) => (isElement(t) && t.name === 'p:spTree' ? change(t) : t)) },
    ),
  }
}

export interface Seat {
  readonly group: ShapeId | undefined
  readonly after: ShapeId | undefined
}
export interface SeatBetween {
  readonly group?: ShapeId | undefined
  readonly after?: ShapeId | undefined
  readonly before?: ShapeId | 'end' | undefined
}
export interface Seated {
  readonly element: Element
  readonly id: ShapeId
  readonly seat: Seat
  readonly groups: readonly Element[]
}
export function everyShape(slide: Element | undefined): readonly Seated[] {
  const found: Seated[] = []
  const walk = (parent: Element, group: ShapeId | undefined, groups: readonly Element[]): void => {
    let after: ShapeId | undefined
    for (const e of shapeElements(parent)) {
      const id = idOfShape(e)
      if (id === undefined) continue
      found.push({ element: e, id, seat: { group, after }, groups })
      if (e.name === 'p:grpSp') walk(e, id, [...groups, e])
      after = id
    }
  }
  const root = treeRoot(slide)
  if (root !== undefined) walk(root, undefined, [])
  return found
}
export const treeWith = (...shapes: readonly Element[]): Element =>
  element('p:sld', {}, [element('p:cSld', {}, [element('p:spTree', {}, shapes)])])
export const seated = (slide: Element | undefined, id: ShapeId): Seated | undefined =>
  everyShape(slide).find((s) => s.id === id)
export const shapeAt = (slide: Element | undefined, id: ShapeId): Element | undefined => seated(slide, id)?.element

export function changeShape(slide: Element, id: ShapeId, change: (e: Element) => Element | undefined): Element {
  const walk = (parent: Element): Element => {
    const children = parent.children.flatMap((c) => {
      if (!isElement(c) || !isShape(c)) return [c]
      const next = c.attributes[ownId] === id ? change(c) : c.name === 'p:grpSp' ? walk(c) : c
      return next === undefined ? [] : [next]
    })
    return children.length === parent.children.length && children.every((c, i) => c === parent.children[i])
      ? parent
      : { ...parent, children }
  }
  return mapTree(slide, walk)
}
export function seatShape(slide: Element, seat: SeatBetween, shape: Element): Element {
  const into = (parent: Element): Element => {
    const shapes = shapeElements(parent),
      place = spotBetween(
        shapes.map((s) => s.attributes[ownId]),
        seat.after,
        seat.before,
        shape.attributes[ownId] ?? '',
      ),
      next = place === undefined ? undefined : shapes[place]
    const spot =
      next === undefined
        ? parent.children.findLastIndex((c) => isElement(c) && c.name !== 'p:extLst') + 1
        : parent.children.indexOf(next)
    return { ...parent, children: [...parent.children.slice(0, spot), shape, ...parent.children.slice(spot)] }
  }
  return seat.group === undefined ? mapTree(slide, into) : changeShape(slide, seat.group, into)
}
export const topOf = (slide: Element | undefined): ShapeId | undefined => {
  const last = shapeElements(treeRoot(slide)).at(-1)
  return last === undefined ? undefined : idOfShape(last)
}
export function shapeNumbers(taken: Element | undefined): (id: string) => number {
  const used = new Set<number>()
  if (taken !== undefined)
    for (const node of everyElement(taken)) {
      if (node.name === 'p:cNvPr') used.add(Number(node.attributes['id']))
    }
  return (id) => {
    for (let turn = 0; ; turn++) {
      const number =
        10_000_000 + (Number.parseInt(contentMark(bytesOfText(`${id}/${turn}`)).slice(0, 8), 16) % 2_000_000_000)
      if (used.has(number)) continue
      used.add(number)
      return number
    }
  }
}
export const numberFor = (id: string, taken: Element | undefined): number => shapeNumbers(taken)(id)
export function freeName(slide: Element | undefined, kind: string, beside = 0): string {
  const shapes = everyShape(slide),
    used = new Set(shapes.map((s) => / (\d+)$/.exec(aboutShape(s.element)?.attributes['name'] ?? '')?.[1]))
  let number = shapes.length + 1
  for (let left = beside; used.has(String(number)) || left-- > 0;) number++
  return `${kind} ${number}`
}
