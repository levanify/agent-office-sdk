import { Schema } from 'effect'
import { UserText } from '@office/core'
import { LinkId, type Link } from '@office/draw'
import { child, elementsOf, withAttributes, withChildren, type Element } from '@office/ooxml'
import type { Doc } from '../model/doc.ts'
import { paragraphsIn } from '../model/flow.ts'
import { readInline } from '../model/inline.ts'
import { eachLinked } from '../model/link-controls.ts'
import { idOf } from '../model/tree.ts'
const readUserText = Schema.decodeUnknownSync(UserText)

const shownIn = (content: Element): string =>
  readInline(content)
    .pieces.filter((x) => x.deleted === undefined)
    .map((x) => x.text)
    .join('')
const tagged = (control: Element, id: string): Element =>
  withChildren(
    control,
    control.children.map((c) =>
      typeof c === 'string' || c.name !== 'w:sdtPr'
        ? c
        : withChildren(
            c,
            c.children.map((x) =>
              typeof x === 'string' || x.name !== 'w:tag' ? x : withAttributes(x, { 'w:val': `office:${id}` }),
            ),
          ),
    ),
  )
export function readLinked(doc: Doc, links: readonly Link[]): void {
  const known = new Map(links.map((l) => [String(l.id), l])),
    taken = new Set<string>()
  const freshId = (id: string): LinkId => {
    let n = 2
    while (known.has(`${id}c${n}`) || taken.has(`${id}c${n}`)) n++
    return Schema.decodeUnknownSync(LinkId)(`${id}c${n}`)
  }
  for (const story of doc.stories)
    for (const p of paragraphsIn(story.blocks)) {
      const block = idOf(p)
      if (block === undefined) continue
      const next = eachLinked(p, (control, said) => {
        const link = known.get(said),
          content = child(control, 'w:sdtContent')
        if (link === undefined || content === undefined || shownIn(content) !== link.shown)
          return content === undefined ? [] : elementsOf(content)
        const id = taken.has(link.id) ? freshId(link.id) : link.id
        taken.add(id)
        doc.margin.putLink(id, { ...link, id, at: readUserText(`${block}/${id}`) })
        return [id === link.id ? control : tagged(control, id)]
      })
      if (next !== p) doc.change(block, () => next)
    }
}
