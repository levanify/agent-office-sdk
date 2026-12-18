import { longestRun } from '@office/core'
import { isElement, withChildren, type Element } from '@office/ooxml'
import type { DeckChange } from '../model/changes.ts'
import { timingChange } from '../model/grouping.ts'
import type { ShapeId } from '../model/ids.ts'
import { keptXml } from '../model/parts.ts'
import { everyShape, isShape, numberOfShape, type Seated } from '../model/shape-tree.ts'
import { arrivingShape } from './arriving-shape.ts'
import { isFooter } from './seen-slide.ts'
import { placeChange, type PlacePair } from './taken-positions.ts'
import type { Upload } from './taken-shape.ts'
import type { SlideEntry } from '../model/slides.ts'

export interface Structure { readonly slide: SlideEntry; readonly came: Element; readonly root: Element; readonly gone: ReadonlySet<ShapeId>; readonly pairs: ReadonlyMap<ShapeId, PlacePair>; readonly leaving: ReadonlySet<ShapeId> }
const shellOf = (group: Element): Element => withChildren(group, group.children.filter((c) => !isElement(c) || !isShape(c)))

export function takenStructure(upload: Upload, { slide, came, root, gone, pairs, leaving }: Structure): void {
  const { taking } = upload, wanted = everyShape(came), tree = (): Element => taking.work.tree(slide.path) ?? came, here = (): ReadonlyMap<ShapeId, Seated> => new Map(everyShape(tree()).map((s) => [s.id, s])), start = here()
  const inside = (group: Seated): readonly Seated[] => wanted.filter((s) => s.groups.includes(group.element)), isNew = (s: Seated): boolean => !start.has(s.id), nameOf = (id: ShapeId): string => pairs.get(id)?.gave.on.shapes.find((s) => s.id === pairs.get(id)?.gave.seat.id)?.view.name ?? 'a shape'
  const broughtWhole = new Set<ShapeId>(), regrouping: DeckChange[] = [], newShells = new Set<ShapeId>()
  for (const s of wanted) if (isNew(s) && s.element.name === 'p:grpSp' && inside(s).some((i) => !isNew(i))) newShells.add(s.id)
  const placed = new Set([...start].flatMap(([id, s]) => (wanted.find((w) => w.id === id)?.seat.group === s.seat.group ? [id] : []))), before = (s: Seated): ShapeId | undefined => {
    const siblings = wanted.filter((w) => w.seat.group === s.seat.group), at = siblings.findIndex((w) => w.id === s.id)
    return siblings.slice(0, at).findLast((w) => placed.has(w.id))?.id
  }
  const regroups = wanted.filter((s) => start.has(s.id) && start.get(s.id)?.seat.group !== s.seat.group)
  for (const s of wanted) {
    if (s.seat.group !== undefined && broughtWhole.has(s.seat.group)) { broughtWhole.add(s.id); continue }
    const seat = { group: s.seat.group, after: before(s) }, moved = regroups.includes(s)
    if (newShells.has(s.id)) regrouping.push({ kind: 'addShape', slide: slide.id, ...seat, xml: keptXml(arrivingShape(upload, slide.id, shellOf(s.element), root).shape) })
    else if (isNew(s)) {
      const arrived = arrivingShape(upload, slide.id, s.element, root), list: readonly DeckChange[] = [...arrived.changes, { kind: 'addShape', slide: slide.id, ...seat, xml: keptXml(arrived.shape) }]
      broughtWhole.add(s.id)
      if (s.seat.group !== undefined && (newShells.has(s.seat.group) || regroups.length > 0)) regrouping.push(...list); else taking.put('addShape', list, 'a new shape')
    } else if (moved) regrouping.push({ kind: 'moveShape', slide: slide.id, shape: s.id, ...seat })
    else continue
    placed.add(s.id)
  }
  const emptied = [...start.values()].filter((s) => gone.has(s.id) && s.element.name === 'p:grpSp' && regroups.some((r) => start.get(r.id)?.groups.includes(s.element) === true))
  if (regrouping.length > 0) {
    const touched = new Set([...regroups.map((s) => s.seat.group), ...regroups.map((s) => start.get(s.id)?.seat.group)]), within = wanted.filter((s) => regroups.includes(s) || s.seat.group !== undefined && touched.has(s.seat.group) || touched.has(s.id))
    regrouping.push(...within.flatMap((s) => { const pair = pairs.get(s.id), mine = start.get(s.id); return pair === undefined || mine === undefined ? [] : placeChange(slide.id, mine.element, pair, true) }), ...emptied.map((s): DeckChange => ({ kind: 'removeShape', slide: slide.id, shape: s.id })))
    taking.put('groupShapes', regrouping, 'a group')
  }
  for (const s of start.values()) {
    if (!gone.has(s.id) || leaving.has(s.id) || !here().has(s.id) || s.groups.some((g) => [...start.values()].some((o) => o.element === g && gone.has(o.id)))) continue
    const lost = new Set([s, ...[...start.values()].filter((i) => i.groups.includes(s.element))].map((i) => numberOfShape(i.element)))
    taking.put('deleteShapes', [...timingChange(slide.id, tree(), lost), { kind: 'removeShape', slide: slide.id, shape: s.id }], `"${nameOf(s.id)}"`)
  }
  takenOrder(upload, slide, wanted, start, pairs)
}
function takenOrder({ taking, program }: Upload, slide: SlideEntry, wanted: readonly Seated[], start: ReadonlyMap<ShapeId, Seated>, pairs: ReadonlyMap<ShapeId, PlacePair>): void {
  const ranks = new Map([...start.keys()].map((id, i) => [id, i]))
  for (const [, siblings] of Map.groupBy(wanted, (s) => s.seat.group)) {
    const stayed = siblings.filter((s) => (program.keepsItAll || !isFooter(s.element)) && start.has(s.id) && start.get(s.id)?.seat.group === s.seat.group && pairs.has(s.id)), run = longestRun(stayed.map((s) => ranks.get(s.id) ?? 0)), still = new Set(stayed.filter((_, i) => run.has(i)).map((s) => s.id))
    for (const [i, s] of siblings.entries()) {
      if (!stayed.includes(s) || still.has(s.id)) continue
      taking.put('arrangeShapes', [{ kind: 'moveShape', slide: slide.id, shape: s.id, group: s.seat.group, after: siblings[i - 1]?.id }], `the order of shapes`)
      still.add(s.id)
    }
  }
}
