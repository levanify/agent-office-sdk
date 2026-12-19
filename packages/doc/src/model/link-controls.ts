import type { Link } from '@office/draw'
import { child, elementsOf, withChildren, type Element } from '@office/ooxml'
import { controlled, readSpot } from './address.ts'
import type { DocReader } from './doc.ts'
import { isLinkedControl, tagOf, wrappers } from './inline.ts'
import { joinedRuns } from './inline-tree.ts'
import type { Making } from './making.ts'
import { linkTag } from './targets.ts'
import { runOf } from './text-changes.ts'

type Content = (inside: readonly Element[]) => readonly Element[]
function withControl(parent: Element, tag: string, whole: boolean, change: Content): Element {
  return withChildren(parent, parent.children.flatMap((c): readonly (Element | string)[] => {
    if (typeof c === 'string' || !wrappers.has(c.name)) return [c]
    const body = child(c, 'w:sdtContent')
    if (tagOf(c) !== tag || body === undefined) return [withControl(c, tag, whole, change)]
    const next = change(elementsOf(body))
    return whole ? next : [withChildren(c, c.children.map((x) => (x === body ? withChildren(body, next) : x)))]
  }))
}
export function eachLinked(parent: Element, change: (control: Element, id: string) => readonly Element[]): Element {
  const children = parent.children.flatMap((c): readonly (Element | string)[] => {
    if (typeof c === 'string' || !wrappers.has(c.name)) return [c]
    const inside = eachLinked(c, change)
    return isLinkedControl(c) ? change(inside, tagOf(c)?.slice(7) ?? '') : [inside]
  })
  return children.length === parent.children.length && children.every((c, i) => c === parent.children[i]) ? parent : withChildren(parent, children)
}
const near = (doc: DocReader, link: Link): ReturnType<typeof controlled> => controlled(doc, link.id, readSpot(link.at)?.block)
export function showLink(making: Making, link: Link): boolean {
  const at = near(making.doc, link)
  if (at === undefined) return false
  making.change(at.id, (p) => withControl(p, linkTag(link.id), false, (inside) => [runOf(link.shown, child(inside.find((e) => e.name === 'w:r'), 'w:rPr'))]))
  return true
}
export function freeLink(making: Making, link: Link): void {
  const at = near(making.doc, link)
  if (at !== undefined) making.change(at.id, (p) => joinedRuns(withControl(p, linkTag(link.id), true, (inside) => inside)))
}
