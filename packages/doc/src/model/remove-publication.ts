import { isRefusal, refuse, type Context } from '@office/core'
import { elementsOf, textOf, withChildren, type Element } from '@office/ooxml'
import { checkFields, removing } from './block-steps.ts'
import type { DocReader } from './doc.ts'
import { paragraphsIn } from './flow.ts'
import { Making } from './making.ts'
import { identifier } from './publication.ts'
import { blocksAt, insteadOf } from './targets.ts'
import { idOf } from './tree.ts'

export function removePublication(doc: DocReader, key: string, context: Context) {
  const source = 'ao-source-' + key,
    citation = 'ao-cite-' + key
  const changed: Element[] = [],
    remove: string[] = [],
    headings: Element[] = []
  let entries = 0,
    other = false
  const replace = (p: Element, keep: (node: Element) => boolean, generated: boolean) => {
    const children = p.children.filter((node) => typeof node === 'string' || keep(node))
    const id = idOf(p)
    if (generated && id !== undefined && children.length === 0 && doc.storyOf(id)?.pathTo(id).length === 1)
      remove.push(id)
    else changed.push(withChildren(p, children))
  }
  for (const p of paragraphsIn(doc.body.blocks)) {
    const tags = elementsOf(p).map(identifier)
    if (tags.includes('ao-references')) headings.push(p)
    for (const tag of tags)
      if (tag === source) entries++
      else if (tag?.startsWith('ao-source-')) other = true
    if (!tags.includes(source) && !tags.includes(citation)) continue
    replace(p, (node) => identifier(node) !== source && identifier(node) !== citation, tags.includes(source))
  }
  if (entries !== 1)
    return refuse(
      'invalid',
      entries === 0
        ? 'Choose a source in References'
        : 'Resolve duplicate bibliography entries before removing a source',
    )
  const [heading] = headings
  if (!other && headings.length === 1 && heading !== undefined && textOf(heading) === 'References')
    replace(heading, (node) => identifier(node) !== 'ao-references', true)
  const making = new Making(doc, context),
    steps = [...insteadOf(doc, changed)]
  if (remove.length > 0) {
    const blocks = blocksAt(doc, remove)
    if (isRefusal(blocks)) return blocks
    const wrong = checkFields(doc, blocks)
    if (wrong !== undefined) return wrong
    steps.push(...removing(doc, blocks, making.block))
  }
  return making.steps(steps)
}
