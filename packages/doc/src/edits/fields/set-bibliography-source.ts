import { publication, defineEdit, isRefusal, refuse } from '@office/core'
import { element, elementsOf, withChildren, type Element } from '@office/ooxml'
import { z } from 'zod'
import type { Doc, DocReader } from '../../model/doc.ts'
import { paragraphsIn } from '../../model/flow.ts'
import type { BlockId } from '../../model/ids.ts'
import { Making } from '../../model/making.ts'
import { At, insteadOf, paragraphAt, putting, seatAt } from '../../model/targets.ts'
import { identifier, referenceFor, tagged } from '../../model/publication.ts'
import { removePublication } from '../../model/remove-publication.ts'
import { idOf, withId } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

const upsert = z.strictObject({
  ...publication.shape,
  style: z.optional(publication.shape.style),
  citeAt: z.array(At).min(1).max(500).optional(),
})
const remove = z.strictObject({ key: publication.shape.key, remove: z.literal(true) })
const fields = z.toJSONSchema(upsert.extend(remove.shape), { io: 'input' })
export const setBibliographySource = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'setBibliographySource',
  says: 'Cite a publication at the ends of body paragraphs. Use the same key to update its single bibliography entry and every citation. Supply the full publication details on each update. Use only key and remove: true to remove the entry and all of its citations',
  input: z.union([upsert, remove]).meta({ type: 'object', properties: fields.properties }),
  resolve: (doc, input, context) => {
    if ('remove' in input) return removePublication(doc, input.key, context)
    const { key, author, year, style = 'author-year', citeAt = [] } = input
    const citation = 'ao-cite-' + key,
      source = 'ao-source-' + key,
      targets = new Set<BlockId>()
    const marker = style === 'author-year' ? ' (' + author + ', ' + year + ')' : ' [' + key + ']'
    const reference = referenceFor({ ...input, style })
    for (const address of citeAt) {
      const at = paragraphAt(doc, address)
      if (isRefusal(at)) return at
      if (doc.storyOf(at.id)?.path !== doc.main) return refuse('invalid', 'Choose a body paragraph')
      if (targets.has(at.id)) return refuse('invalid', `${address} is named twice`)
      targets.add(at.id)
    }
    const changed: Element[] = []
    let entries = 0,
      used = 0,
      hasHeading = false
    for (const p of paragraphsIn(doc.body.blocks)) {
      const id = idOf(p),
        requested = id !== undefined && targets.delete(id)
      const tags = elementsOf(p).map(identifier)
      if (tags.includes('ao-references')) hasHeading = true
      if (requested && tags.some((tag) => tag === 'ao-references' || tag?.startsWith('ao-source-')))
        return refuse('invalid', 'Cite the publication in the text outside the bibliography')
      if (!requested && !tags.includes(citation) && !tags.includes(source)) continue
      const children = p.children.map((node) => {
        if (typeof node === 'string') return node
        const tag = identifier(node)
        if (tag === source) {
          entries++
          return reference
        }
        if (tag === citation) {
          used++
          return tagged(citation, marker)
        }
        return node
      })
      if (requested && !tags.includes(citation)) {
        children.push(tagged(citation, marker))
        used++
      }
      changed.push(withChildren(p, children))
    }
    if (targets.size > 0) return refuse('invalid', 'Only paragraphs in the body can be cited')
    if (entries > 1)
      return refuse('invalid', 'More than one bibliography entry uses that key. Resolve the duplicate before updating')
    if (used === 0) return refuse('invalid', 'Name a paragraph to cite the new source with citeAt')
    const making = new Making(doc, context),
      steps = [...insteadOf(doc, changed)]
    if (entries === 0) {
      const seat = seatAt(doc, 'end')
      if (isRefusal(seat)) return seat
      const line = (content: Element) => withId(element('w:p', {}, [content]), making.block())
      const heading = hasHeading ? [] : [line(tagged('ao-references', 'References'))]
      steps.push(putting(seat, [...heading, line(reference)]))
    }
    return making.steps(steps)
  },
  example: { key: 'results', title: 'Quarterly results', author: 'Revenue team', year: 2026, citeAt: ['paragraph 1'] },
})
