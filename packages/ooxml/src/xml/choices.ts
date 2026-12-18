import { child, elementsOf, type Element, type Node } from './element.ts'

export function withoutChoices(e: Element): Element {
  const children = e.children.flatMap((c): readonly Node[] => {
    if (typeof c === 'string') return [c]
    if (c.name !== 'mc:AlternateContent') return [withoutChoices(c)]
    const fallback = child(c, 'mc:Fallback')
    return fallback === undefined ? [] : elementsOf(fallback).map(withoutChoices)
  })
  return children.length === e.children.length && children.every((c, i) => c === e.children[i]) ? e : { ...e, children }
}
