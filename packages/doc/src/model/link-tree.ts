import { elementsOf, withChildren, type Element } from '@office/ooxml'
import { joinedRuns, splitAt } from './inline-tree.ts'
import { divided } from './text-changes.ts'
import { fieldName, readInline } from './inline.ts'
import { drop, valueOf, withProperties } from './tree.ts'
import { fieldsIn, wholeStretch, withoutNodes } from './whole-stretches.ts'

const linkFields = (p: Element, from: number, to: number): ReadonlySet<Element> => new Set(fieldsIn(p).filter((f) => fieldName(f.code) === 'HYPERLINK' && f.from < to && f.to > from).flatMap((f) => f.nodes))
const bare = (run: Element, styles: ReadonlySet<string>): Element => withProperties(run, 'w:rPr', (look) => (styles.has(valueOf(look, 'w:rStyle') ?? '') ? drop(look, 'w:rStyle') : look))
const unlinked = (parent: Element, styles: ReadonlySet<string>): Element => withChildren(parent, parent.children.flatMap((c): readonly (Element | string)[] => {
  if (typeof c === 'string' || c.name === 'w:pPr') return [c]
  if (c.name === 'w:hyperlink') return unlinked(c, styles).children
  return c.name === 'w:r' ? [bare(c, styles)] : [unlinked(c, styles)]
}))
export function relinked(p: Element, first: number, last: number, styles: ReadonlySet<string>, wrap: (runs: readonly Element[]) => readonly Element[]): Element {
  const { from, to } = wholeStretch(p, { from: first, to: last }), clean = withoutNodes(p, linkFields(p, from, to), (run) => bare(run, styles))
  const [before, rest] = divided(splitAt(splitAt(clean, from), to), from), [middle, after] = divided({ name: 'w:p', attributes: {}, children: rest.children }, to - from)
  const inside = unlinked(middle, styles)
  return joinedRuns(withChildren(p, [...before.children, ...(readInline(inside).text === '' ? inside.children : wrap(elementsOf(inside))), ...after.children]))
}
