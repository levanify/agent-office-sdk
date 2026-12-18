import type { Element } from '@office/ooxml'
import type { DeckChange } from './changes.ts'
import type { ShapeId, SlideId } from './ids.ts'
import { everyShape } from './shape-tree.ts'

export function reordered(slide: SlideId, tree: Element, chosen: ReadonlySet<ShapeId>, how: 'front' | 'forward' | 'backward' | 'back'): readonly DeckChange[] {
  const families = new Map<ShapeId | undefined, ShapeId[]>()
  for (const s of everyShape(tree)) families.set(s.seat.group, [...(families.get(s.seat.group) ?? []), s.id])
  return [...families].flatMap(([group, before]) => {
    if (!before.some((id) => chosen.has(id))) return []
    const mine = before.filter((id) => chosen.has(id)), rest = before.filter((id) => !chosen.has(id)), next = how === 'front' ? [...rest, ...mine] : how === 'back' ? [...mine, ...rest] : how === 'forward' ? stepped([...before].reverse(), chosen).reverse() : stepped(before, chosen)
    return inOrder(slide, group, before, next)
  })
}
function stepped(before: readonly ShapeId[], chosen: ReadonlySet<ShapeId>): ShapeId[] {
  const next: ShapeId[] = []
  for (const id of before) {
    const last = next.at(-1)
    if (chosen.has(id) && last !== undefined && !chosen.has(last)) next.splice(-1, 1, id, last); else next.push(id)
  }
  return next
}
function inOrder(slide: SlideId, group: ShapeId | undefined, before: readonly ShapeId[], next: readonly ShapeId[]): readonly DeckChange[] {
  const now = [...before], list: DeckChange[] = []
  for (const [i, id] of next.entries()) {
    if (now[i] === id) continue
    now.splice(now.indexOf(id), 1)
    now.splice(i, 0, id)
    list.push({ kind: 'moveShape', slide, shape: id, group, after: next[i - 1] })
  }
  return list
}
