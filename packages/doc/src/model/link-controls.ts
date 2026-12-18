import type { Link } from '@office/draw'
import { child, elementsOf, withChildren, type Element } from '@office/ooxml'
import { controlled, readSpot } from './address.ts'
import type { DocReader } from './doc.ts'
import { wrappers } from './inline.ts'
import { joinedRuns } from './inline-tree.ts'
import type { Making } from './making.ts'
import { linkTag } from './targets.ts'
import { runOf } from './text-changes.ts'
import { valueOf } from './tree.ts'

type Content = (inside: readonly Element[]) => readonly Element[]
function withControl(parent: Element, tag: string, whole: boolean, change: Content): Element {
  return withChildren(parent, parent.children.flatMap((c): readonly (Element | string)[] => {
    if (typeof c === 'string' || !wrappers.has(c.name)) return [c]
    const body = child(c, 'w:sdtContent')
    if (valueOf(child(c, 'w:sdtPr'), 'w:tag') !== tag || body === undefined) return [withControl(c, tag, whole, change)]
    const next = change(elementsOf(body))
    return whole ? next : [withChildren(c, c.children.map((x) => (x === body ? withChildren(body, next) : x)))]
  }))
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
