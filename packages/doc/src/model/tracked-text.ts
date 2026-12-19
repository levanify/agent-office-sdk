import { refuse, type Context, type Refusal } from '@office/core'
import { child, element, elementsOf, withChildren, type Element } from '@office/ooxml'
import { readInline } from './inline.ts'
import { splitAt } from './inline-tree.ts'
import type { Stretch } from './targets.ts'
import { lookAt, runOf } from './text-changes.ts'
import { asDeleted } from './tracked.ts'
import { sameTree, withProperties } from './tree.ts'

export function trackedText(p: Element, { from, to }: Stretch, proposal: string | ((style: Element) => Element), context: Context): Element | Refusal<'invalid'> {
  const text = typeof proposal === 'string' ? proposal : undefined
  if (text?.includes('\n') === true) return refuse('invalid', 'Track one paragraph at a time')
  if (readInline(p).text.slice(from, to) === text) return refuse('invalid', 'The proposed text is unchanged')
  const split = splitAt(splitAt(p, to), from), left: Element[] = [], right: Element[] = [], chosen: Element[] = []
  let at = 0
  for (const node of elementsOf(split)) {
    if (node.name === 'w:pPr') { left.push(node); continue }
    const end = at + readInline(element('w:p', {}, [node])).text.length
    if (node.name === 'w:r' && elementsOf(node).some((child) => child.name === 'w:fldChar' || child.name === 'w:instrText')) return refuse('invalid', 'Choose a paragraph without Word fields')
    if (end <= from) left.push(node)
    else if (at >= to) right.push(node)
    else if (at < from || end > to || node.name !== 'w:r' || elementsOf(node).some((child) => !['w:rPr', 'w:t', 'w:tab', 'w:br'].includes(child.name))) return refuse('invalid', 'Choose plain text outside links, objects and existing changes')
    else if (child(child(node, 'w:rPr'), 'w:rPrChange') !== undefined) return refuse('invalid', 'Review the existing formatting suggestion first')
    else chosen.push(node)
    at = end
  }
  if (at !== readInline(p).text.length) return refuse('invalid', 'Choose a paragraph with ordinary text')
  const change = (kind: string, runs: readonly Element[]) => element(kind, { 'w:id': 'revision-' + context.ids.next(), 'w:author': context.authorName ?? context.author, 'w:date': context.now }, runs)
  if (typeof proposal === 'string') {
    if (chosen.length > 0) left.push(change('w:del', chosen.map(asDeleted)))
    if (proposal !== '') left.push(change('w:ins', [runOf(proposal, lookAt(p, from, to > from))]))
  } else {
    const styled = chosen.map((run) => withProperties(run, 'w:rPr', (before) => {
      const after = proposal(before)
      if (sameTree(before, after)) return before
      return withChildren(after, [...after.children, change('w:rPrChange', [before])])
    }))
    if (styled.every((run, i) => run === chosen[i])) return refuse('invalid', 'Select text and propose different formatting')
    for (const run of styled) left.push(run)
  }
  return withChildren(p, [...left, ...right])
}
