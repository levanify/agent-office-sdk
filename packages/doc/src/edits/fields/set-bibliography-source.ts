import { defineEdit, isRefusal, refuse } from '@office/core'
import { child, element, elementsOf, withChildren, type Element } from '@office/ooxml'
import { z } from 'zod'
import type { Doc, DocReader } from '../../model/doc.ts'
import { paragraphsIn } from '../../model/flow.ts'
import type { BlockId } from '../../model/ids.ts'
import { Making } from '../../model/making.ts'
import { At, insteadOf, paragraphAt, putting, seatAt } from '../../model/targets.ts'
import { runOf } from '../../model/text-changes.ts'
import { idOf, valueOf, withId } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

const identifier = (e: Element): string | undefined =>
  e.name === 'w:sdt' ? valueOf(child(e, 'w:sdtPr'), 'w:tag') : undefined
const tagged = (tag: string, text: string): Element =>
  element('w:sdt', {}, [
    element('w:sdtPr', {}, [element('w:tag', { 'w:val': tag }), element('w:text')]),
    element('w:sdtContent', {}, [runOf(text, undefined)]),
  ])
const words = z
  .string()
  .trim()
  .min(1)
  .max(500)
  .regex(/^[^\p{Cc}]+$/u)
export const setBibliographySource = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'setBibliographySource',
  says: 'Cite a publication at the ends of body paragraphs. Use the same key to update its single bibliography entry and every citation. Supply the full publication details on each update',
  input: z.strictObject({
    key: z.string().regex(/^[A-Za-z0-9_-]{1,40}$/),
    author: words,
    title: words,
    year: z.int().min(1).max(9999),
    url: z
      .url({ protocol: /^https?$/ })
      .max(2000)
      .optional(),
    style: z.enum(['author-year', 'key']).optional(),
    citeAt: z.array(At).min(1).max(500).optional(),
  }),
  resolve: (doc, { key, author, title, year, url, style = 'author-year', citeAt = [] }, context) => {
    const citation = 'ao-cite-' + key,
      source = 'ao-source-' + key,
      targets = new Set<BlockId>()
    const marker = style === 'author-year' ? ' (' + author + ', ' + year + ')' : ' [' + key + ']'
    const reference = tagged(
      source,
      (style === 'key' ? '[' + key + '] ' : '') +
        author +
        ' (' +
        year +
        '). ' +
        title +
        (url === undefined ? '' : '. ' + url),
    )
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
