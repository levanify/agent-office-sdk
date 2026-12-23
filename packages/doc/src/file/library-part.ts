import { child, element, elementsOf, withChildren, type Element, type Node } from '@office/ooxml'

export function openedLibrary(root: Element): Element {
  const parts = child(root, 'w:docParts')
  return parts === undefined
    ? root
    : withChildren(
        root,
        root.children.flatMap((c): readonly Node[] => (c === parts ? elementsOf(parts) : [c])),
      )
}
export function closedLibrary(root: Element): Element {
  const all = elementsOf(root),
    parts = all.filter((e) => e.name === 'w:docPart')
  return withChildren(root, [
    ...all.filter((e) => e.name !== 'w:docPart'),
    ...(parts.length === 0 ? [] : [element('w:docParts', {}, parts)]),
  ])
}
