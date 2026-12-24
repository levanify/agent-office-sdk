import { at, child, elementsOf, isElement, withAttributes, withChildren, without, type Element } from '@office/ooxml'
import type { DeckChange } from './changes.ts'
import type { ShapeId, SlideId } from './ids.ts'
import { chainOf, type Surroundings } from './inherit.ts'
import {
  around,
  groupPosition,
  intoGroup,
  onSlide,
  outline,
  outOfGroup,
  positionIn,
  transformName,
  transformOf,
  turnedPoint,
  withPosition,
  type Box,
  type GroupPosition,
  type ShapePosition,
} from './position.ts'
import { changedText } from './read-body.ts'
import { pieceChange } from './shape-changes.ts'
import { changeShape, everyShape, numberOfShape, onEachChoice, shapeAt, shapeElements } from './shape-tree.ts'

const near = (a: number, b: number): boolean => Math.abs(a - b) < 0.01
const samePlace = (a: ShapePosition, b: ShapePosition): boolean =>
  near(a.x, b.x) &&
  near(a.y, b.y) &&
  near(a.width, b.width) &&
  near(a.height, b.height) &&
  near(a.rotation, b.rotation) &&
  a.flipH === b.flipH &&
  a.flipV === b.flipV
export const ownPosition = (around: Surroundings, shape: Element): ShapePosition | undefined =>
  positionIn(chainOf(around, shape))

type Ends = readonly [readonly [number, number], readonly [number, number]]
export function endsOf(line: ShapePosition): Ends {
  const mx = line.x + line.width / 2,
    my = line.y + line.height / 2,
    left = line.x,
    right = line.x + line.width,
    top = line.y,
    bottom = line.y + line.height
  const start = [line.flipH ? right : left, line.flipV ? bottom : top] as const,
    end = [line.flipH ? left : right, line.flipV ? top : bottom] as const
  return [turnedPoint(start[0], start[1], mx, my, line.rotation), turnedPoint(end[0], end[1], mx, my, line.rotation)]
}
export function between(
  start: readonly [number, number],
  end: readonly [number, number],
  rotation: number,
): ShapePosition {
  const mx = (start[0] + end[0]) / 2,
    my = (start[1] + end[1]) / 2,
    [ax, ay] = turnedPoint(start[0], start[1], mx, my, -rotation),
    [bx, by] = turnedPoint(end[0], end[1], mx, my, -rotation)
  return {
    x: Math.min(ax, bx),
    y: Math.min(ay, by),
    width: Math.abs(bx - ax),
    height: Math.abs(by - ay),
    rotation,
    flipH: bx < ax - 0.001,
    flipV: by < ay - 0.001,
  }
}
function carried(
  point: readonly [number, number],
  before: ShapePosition,
  after: ShapePosition,
): readonly [number, number] {
  const bx = before.x + before.width / 2,
    by = before.y + before.height / 2,
    [px, py] = turnedPoint(point[0], point[1], bx, by, -before.rotation)
  const fx = before.width === 0 ? 0 : (px - bx) / before.width,
    fy = before.height === 0 ? 0 : (py - by) / before.height
  const ax = after.x + after.width / 2,
    ay = after.y + after.height / 2,
    x = ax + (before.flipH === after.flipH ? fx : -fx) * after.width,
    y = ay + (before.flipV === after.flipV ? fy : -fy) * after.height
  return turnedPoint(x, y, ax, ay, after.rotation)
}

const places = (around: Surroundings, tree: Element): ReadonlyMap<string, ShapePosition> =>
  new Map(
    everyShape(tree).flatMap((s) => {
      const own = ownPosition(around, s.element)
      return own === undefined ? [] : [[s.id, onSlide(own, s.groups)] as const]
    }),
  )
const tied = (line: Element, end: 'a:stCxn' | 'a:endCxn'): string | undefined =>
  at(line, 'p:nvCxnSpPr', 'p:cNvCxnSpPr', end)?.attributes['id']
const untied = (line: Element, ends: readonly string[]): Element =>
  withChildren(
    line,
    line.children.map((c) =>
      !isElement(c) || c.name !== 'p:nvCxnSpPr'
        ? c
        : withChildren(
            c,
            c.children.map((d) => (isElement(d) && d.name === 'p:cNvCxnSpPr' ? without(d, ...ends) : d)),
          ),
    ),
  )
const placed = (tree: Element, id: ShapeId, next: Element): Element => changeShape(tree, id, () => next)
const withTransform = (shape: Element, transform: Element): Element => {
  if (shape.name === 'p:graphicFrame')
    return withChildren(
      shape,
      shape.children.map((c) => (isElement(c) && c.name === 'p:xfrm' ? transform : c)),
    )
  const look = shape.name === 'p:grpSp' ? 'p:grpSpPr' : 'p:spPr'
  return withChildren(
    shape,
    shape.children.map((c) =>
      !isElement(c) || c.name !== look
        ? c
        : withChildren(c, [transform, ...c.children.filter((d) => !isElement(d) || d.name !== 'a:xfrm')]),
    ),
  )
}
export const positioned = (whole: Element, next: ShapePosition, inner?: Box): Element =>
  onEachChoice(whole, (shape) =>
    withTransform(shape, withPosition(transformOf(shape), transformName(shape), next, inner)),
  )

export function withFittedGroups(tree: Element, groups: readonly ShapeId[], surround: Surroundings): Element {
  return [...groups].reverse().reduce((now, id) => {
    const group = shapeAt(now, id)
    if (group === undefined) return now
    const children = shapeElements(group).flatMap((c) => {
      const own = ownPosition(surround, c)
      return own === undefined ? [] : [outline(own)]
    })
    if (children.length === 0) return now
    const before = groupPosition(group),
      inner = around(children),
      outer = groupAround(before, inner)
    return samePlace(before, outer) &&
      near(inner.x, before.inner.x) &&
      near(inner.y, before.inner.y) &&
      near(inner.width, before.inner.width) &&
      near(inner.height, before.inner.height)
      ? now
      : placed(now, id, positioned(group, outer, inner))
  }, tree)
}
function groupAround(before: GroupPosition, inner: Box): ShapePosition {
  const upright = { ...inner, rotation: 0, flipH: false, flipV: false },
    shown = outOfGroup(upright, before)
  return { ...shown, rotation: before.rotation, flipH: before.flipH, flipV: before.flipV }
}

export function movedShapes(
  slide: SlideId,
  surround: Surroundings,
  next: ReadonlyMap<ShapeId, ShapePosition>,
): readonly DeckChange[] {
  const before = surround.slide,
    was = places(surround, before)
  let tree = before
  for (const [id, position] of next) {
    const seat = everyShape(tree).find((s) => s.id === id)
    if (seat === undefined) continue
    const groups = seat.groups.flatMap((g) => {
      const own = everyShape(tree).find((s) => s.element === g)
      return own === undefined ? [] : [own.id]
    })
    const inner = seat.groups.reduce<ShapePosition>((b, g) => intoGroup(b, groupPosition(g)), position)
    tree = withFittedGroups(
      placed(
        tree,
        id,
        positioned(
          seat.element,
          inner,
          seat.element.name === 'p:grpSp' ? groupPosition(seat.element).inner : undefined,
        ),
      ),
      groups,
      surround,
    )
  }
  const now = places(surround, tree),
    numbers = new Map(everyShape(tree).map((s) => [numberOfShape(s.element), s.id]))
  for (const line of everyShape(tree)) {
    if (line.element.name !== 'p:cxnSp') continue
    const here = now.get(line.id),
      earlier = was.get(line.id)
    if (here === undefined || earlier === undefined) continue
    const [oldStart, oldEnd] = endsOf(earlier),
      [start, end] = endsOf(here),
      loose: string[] = []
    const follow = (
      name: 'a:stCxn' | 'a:endCxn',
      old: readonly [number, number],
      at: readonly [number, number],
    ): readonly [number, number] => {
      const to = numbers.get(tied(line.element, name) ?? ''),
        from = to === undefined ? undefined : was.get(to),
        there = to === undefined ? undefined : now.get(to)
      if (from === undefined || there === undefined) return at
      const wanted = samePlace(from, there) ? old : carried(old, from, there)
      if (!next.has(line.id) || (near(wanted[0], at[0]) && near(wanted[1], at[1]))) return wanted
      loose.push(name)
      return at
    }
    const a = follow('a:stCxn', oldStart, start),
      b = follow('a:endCxn', oldEnd, end),
      position = between(a, b, here.rotation)
    const still = near(a[0], start[0]) && near(a[1], start[1]) && near(b[0], end[0]) && near(b[1], end[1])
    if (still && loose.length === 0) continue
    const within = line.groups.reduce<ShapePosition>((p, g) => intoGroup(p, groupPosition(g)), position),
      moved = still ? line.element : positioned(line.element, within)
    tree = placed(tree, line.id, loose.length === 0 ? moved : untied(moved, loose))
  }
  return positionChanges(slide, before, tree)
}
const sameSize = (a: Element | undefined, b: Element): boolean => {
  const x = child(a, 'a:ext'),
    y = child(b, 'a:ext')
  return x?.attributes['cx'] === y?.attributes['cx'] && x?.attributes['cy'] === y?.attributes['cy']
}
export function positionChanges(slide: SlideId, before: Element, after: Element): readonly DeckChange[] {
  const old = new Map(everyShape(before).map((s) => [s.id, s.element]))
  return everyShape(after).flatMap((s) => {
    const was = old.get(s.id),
      list: DeckChange[] = []
    if (was === undefined || was === s.element) return list
    const from = transformOf(was),
      to = transformOf(s.element)
    if (to !== undefined && (from === undefined || JSON.stringify(from) !== JSON.stringify(to)))
      list.push(
        pieceChange(
          slide,
          s.id,
          'position',
          sameSize(from, to) || child(s.element, 'p:txBody') === undefined
            ? to
            : withAttributes(to, { [changedText]: '1' }),
        ),
      )
    const about = (e: Element): Element | undefined => elementsOf(e).find((c) => c.name.startsWith('p:nv'))
    if (about(was) !== about(s.element)) list.push(pieceChange(slide, s.id, 'about', about(s.element)))
    return list
  })
}
export function untiedFrom(slide: SlideId, tree: Element, gone: ReadonlySet<string>): readonly DeckChange[] {
  return everyShape(tree).flatMap((s) => {
    if (s.element.name !== 'p:cxnSp') return []
    const ends = (['a:stCxn', 'a:endCxn'] as const).filter((end) => gone.has(tied(s.element, end) ?? ''))
    return ends.length === 0 ? [] : [pieceChange(slide, s.id, 'about', child(untied(s.element, ends), 'p:nvCxnSpPr'))]
  })
}
