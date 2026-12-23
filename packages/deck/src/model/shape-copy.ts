import { diagramCopies, drawingIds } from './diagram-parts.ts'
import type { ArtifactId, Context } from '@office/core'
import {
  child,
  element,
  elementsOf,
  isElement,
  withAttributes,
  withChild,
  withChildren,
  without,
  type Element,
} from '@office/ooxml'
import { carryParts, ownedBy, withFreshIds, withoutJumps } from './carry.ts'
import type { DeckChange } from './changes.ts'
import type { DeckReader } from './deck.ts'
import type { ShapeId } from './ids.ts'
import { chainOf, type Surroundings } from './inherit.ts'
import { ownPosition, positioned } from './moving.ts'
import { withItsNames } from './names.ts'
import { order } from './order.data.ts'
import { keptXml, withRenamedTargets } from './parts.ts'
import { onSlide, transformOf } from './position.ts'
import { everyShape, idOfShape, isShape, numberFor, numberOfShape, treeWith } from './shape-tree.ts'
import { placeholderOf, type ShapeView } from './shapes.ts'
import { marginCopies } from './slide-copy.ts'
import type { SlideEntry } from './slides.ts'
import { styleLayers } from './text-layers.ts'

function renumbered(shapes: readonly Element[], on: Element | undefined): readonly Element[] {
  const numbers = new Map<string, string>(),
    own = new Map<string, string>()
  for (const s of everyShape(treeWith(...shapes))) {
    const number = String(numberFor(s.id, on)),
      before = numberOfShape(s.element)
    own.set(s.id, number)
    if (!numbers.has(before)) numbers.set(before, number)
  }
  const walk = (e: Element, shape: { readonly id: string; readonly before: string }): Element => {
    const id = isShape(e) ? idOfShape(e) : undefined,
      within = id === undefined ? shape : { id, before: numberOfShape(e) }
    const tied = e.children.filter((c) => !isElement(c) || !isTie(c) || numbers.has(c.attributes['id'] ?? ''))
    const next = withChildren(
      e,
      tied.map((c) => (isElement(c) ? walk(c, within) : c)),
    )
    if (isTie(e)) return withAttributes(next, { id: numbers.get(e.attributes['id'] ?? '') })
    if (e.name !== 'p:cNvPr') return next
    const before = e.attributes['id'] ?? ''
    return withAttributes(next, {
      id: before === within.before ? own.get(within.id) : numberFor(`${within.id}/${before}`, on),
    })
  }
  return shapes.map((s) => walk(s, { id: '', before: '' }))
}
const isTie = (e: Element): boolean => e.name === 'a:stCxn' || e.name === 'a:endCxn'
function freed(surround: Surroundings, shape: Element): Element {
  if (placeholderOf(shape) === undefined) return shape
  const chain = chainOf(surround, shape),
    body = child(shape, 'p:txBody'),
    own = ownPosition(surround, shape)
  const bare = withChildren(
    shape,
    shape.children.map((c) =>
      !isElement(c) || !c.name.startsWith('p:nv')
        ? c
        : withChildren(
            c,
            c.children.map((d) => (isElement(d) && d.name === 'p:nvPr' ? without(d, 'p:ph') : d)),
          ),
    ),
  )
  const inherited = chain.shapes.slice(1),
    geometry = [shape, ...inherited].map((s) => elementsOf(child(s, 'p:spPr') ?? s)),
    first = (names: readonly string[]): Element | undefined =>
      geometry.flatMap((list) => list.filter((e) => names.includes(e.name)))[0]
  const look = child(bare, 'p:spPr') ?? element('p:spPr'),
    parts = [
      first(['a:custGeom', 'a:prstGeom']) ?? element('a:prstGeom', { prst: 'rect' }, [element('a:avLst')]),
      first(['a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill']),
      first(['a:ln']),
      first(['a:effectLst', 'a:effectDag']),
    ]
  const styled = withChildren(
    bare,
    bare.children.map((c) => {
      if (!isElement(c)) return c
      if (c.name === 'p:spPr')
        return parts.reduce<Element>(
          (now, part) => (part === undefined ? now : withChild(now, part, order.shapeLook)),
          look,
        )
      if (c.name !== 'p:txBody') return c
      const layers = styleLayers(surround, shape),
        settings = [body, ...inherited.map((s) => child(s, 'p:txBody'))].flatMap((b) => {
          const e = child(b, 'a:bodyPr')
          return e === undefined ? [] : [e]
        })
      const merged = [...settings].reverse().reduce(
        (all, e) => ({
          ...e,
          attributes: { ...all.attributes, ...e.attributes },
          children: e.children.length === 0 ? all.children : e.children,
        }),
        element('a:bodyPr'),
      )
      return withChild(withChild(c, merged, order.textBody), element('a:lstStyle', {}, layers), order.textBody)
    }),
  )
  return own === undefined ? styled : positioned(styled, own)
}

export interface CopyPlace {
  readonly slide: SlideEntry
  readonly surround: Surroundings
  readonly moveX: number
  readonly moveY: number
  readonly keepBoxes: boolean
}
export function copiedShapes(
  deck: DeckReader,
  source: DeckReader,
  from: Surroundings,
  sourceSlide: SlideEntry,
  shapes: readonly ShapeView[],
  to: CopyPlace,
  top: ShapeId | undefined,
  context: Pick<Context, 'ids'>,
  origin?: ArtifactId,
): readonly DeckChange[] {
  const allocate = drawingIds(deck, to.slide)
  const made = shapes.map((shape) => {
    const own = ownPosition(from, shape.element),
      free = to.keepBoxes ? shape.element : freed(from, shape.element)
    const there = own === undefined ? free : positionedAt(free, shape, own, to),
      named = withItsNames(there, from.slide),
      fresh = withFreshIds(source === deck ? named : withoutJumps(named), context),
      diagrams = diagramCopies(source, sourceSlide, fresh.tree, to.slide, allocate),
      carried = carryParts(source, deck, [...ownedBy(fresh.tree), ...diagrams.drawings], context, origin)
    return {
      shape,
      fresh,
      carried,
      attached: diagrams.attach(carried.renamed),
      tree: withRenamedTargets(fresh.tree, carried.renamed),
    }
  })
  const numbered = renumbered(
    made.map((m) => m.tree),
    to.surround.slide,
  )
  let after = top
  return made.flatMap(({ shape, fresh, carried, attached, tree }, i): readonly DeckChange[] => {
    const added: DeckChange = { kind: 'addShape', slide: to.slide.id, after, xml: keptXml(numbered[i] ?? tree) }
    after = fresh.named.get(shape.id) ?? after
    return [
      ...carried.changes,
      ...attached,
      added,
      ...[...fresh.named].flatMap(([was, id]) =>
        marginCopies(source, `${sourceSlide.id}/${was}`, `${to.slide.id}/${id}`, fresh.named, context),
      ),
    ]
  })
}
function positionedAt(
  shape: Element,
  view: ShapeView,
  own: NonNullable<ReturnType<typeof ownPosition>>,
  to: CopyPlace,
): Element {
  const now = onSlide(own, view.groups),
    transform = transformOf(shape)
  if (to.moveX === 0 && to.moveY === 0 && view.groups.length === 0 && (transform !== undefined || to.keepBoxes))
    return shape
  return positioned(shape, { ...now, x: now.x + to.moveX, y: now.y + to.moveY })
}
