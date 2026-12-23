import { child, elementsOf, withChildren, type Element, type Node } from '@office/ooxml'
import { drop, put } from '../model/tree.ts'
import { withMark, type Tracker } from './track-paragraph.ts'

const blocks: ReadonlySet<string> = new Set(['w:p', 'w:tbl', 'w:sdt'])
const lookOf = (p: Element): Element | undefined => child(p, 'w:pPr')
const inside = (p: Element): readonly Element[] => elementsOf(p).filter((c) => c.name !== 'w:pPr')
const markOf = (p: Element): 'w:ins' | 'w:del' | undefined => {
  const mark = p.name === 'w:p' ? child(lookOf(p), 'w:rPr') : undefined
  return child(mark, 'w:ins') !== undefined ? 'w:ins' : child(mark, 'w:del') !== undefined ? 'w:del' : undefined
}
const withLook = (p: Element, look: Element | undefined): Element =>
  withChildren(p, [...(look === undefined ? [] : [look]), ...inside(p)])
function standing(p: Element): Element {
  const look = lookOf(p),
    mark = child(look, 'w:rPr')
  if (look === undefined || mark === undefined) return p
  const rest = drop(mark, 'w:ins', 'w:del')
  return withLook(p, rest.children.length === 0 ? drop(look, 'w:rPr') : put(look, rest))
}
const lastStanding = (paragraphs: readonly Element[]): readonly Element[] =>
  paragraphs.map((p, i) => (i === paragraphs.length - 1 ? standing(p) : p))
const joined = (gone: Element, made: Element): Element =>
  withLook(withChildren(made, [...inside(gone), ...inside(made)]), lookOf(made))

export function endStanding(children: readonly Node[], tracker: Tracker): readonly Node[] {
  const units = children.flatMap((c) => (typeof c !== 'string' && blocks.has(c.name) ? [c] : [])),
    at = units.findLastIndex((c) => markOf(c) === undefined),
    before = units[at],
    ending = units.slice(at + 1),
    [place] = ending,
    gone = ending.filter((p) => markOf(p) === 'w:del'),
    [firstMade, ...laterMade] = ending.filter((p) => markOf(p) === 'w:ins'),
    lastGone = gone.at(-1)
  if (place === undefined) return children
  const changed = new Map<Element, readonly Element[]>(ending.map((p) => [p, []]))
  if (firstMade !== undefined && lastGone !== undefined)
    changed.set(place, lastStanding([...gone.slice(0, -1), joined(lastGone, firstMade), ...laterMade]))
  else if (before?.name !== 'w:p' || child(lookOf(before), 'w:sectPr') !== undefined)
    changed.set(place, lastStanding(ending))
  else {
    changed.set(before, [withMark(before, lastGone === undefined ? 'w:ins' : 'w:del', tracker)])
    changed.set(
      place,
      ending.map((p, i) =>
        i < ending.length - 1 ? p : lastGone === undefined ? standing(p) : withLook(p, lookOf(before)),
      ),
    )
  }
  return children.flatMap((c): readonly Node[] => (typeof c === 'string' ? [c] : (changed.get(c) ?? [c])))
}
