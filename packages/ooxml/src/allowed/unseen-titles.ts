import { attribute, child, flagAt, withChildren, type Element, type Node } from '../xml/element.ts'

const axes: ReadonlySet<string> = new Set(['c:catAx', 'c:valAx', 'c:dateAx', 'c:serAx'])
function isGone(e: Element): boolean {
  if (e.name === 'cx:axis') return flagAt(e, 'hidden') === true
  const gone = axes.has(e.name) ? child(e, 'c:delete') : undefined
  return gone !== undefined && (attribute(gone, 'val') === undefined || flagAt(gone, 'val') === true)
}
export function withoutUnseenTitles(e: Element): Element {
  const gone = isGone(e), children = e.children.flatMap((c): readonly Node[] => (typeof c === 'string' ? [c] : gone && c.name.endsWith(':title') ? [] : [withoutUnseenTitles(c)]))
  return children.length === e.children.length && children.every((c, i) => c === e.children[i]) ? e : withChildren(e, children)
}
