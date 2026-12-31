import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { child, element, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { sectionOf } from '../../model/measures.ts'
import { sectionStep } from '../../model/section-changes.ts'
import { instead, putting, seatAt, Where } from '../../model/targets.ts'
import { runOf } from '../../model/text-changes.ts'
import { drop, put, setting, withId, withoutIds, withProperties } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

const kinds = {
  'next page': 'nextPage',
  'same page': 'continuous',
  'even page': 'evenPage',
  'odd page': 'oddPage',
} as const
const following = (p: Element, kind: string): Element => {
  const numbers = child(p, 'w:pgNumType'),
    bare = drop(p, 'w:headerReference', 'w:footerReference', 'w:sectPrChange'),
    counted =
      numbers === undefined
        ? bare
        : put(bare, {
            ...numbers,
            attributes: Object.fromEntries(Object.entries(numbers.attributes).filter(([name]) => name !== 'w:start')),
          })
  return kind === 'nextPage' ? drop(counted, 'w:type') : put(counted, setting('w:type', kind))
}
export const insertBreak = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'insertBreak',
  says: 'Starts a new page, column or section. A new section can have its own page size, margins, columns, headers and page numbers',
  input: taking({
    where: Where,
    kind: Schema.Literals(['page', 'column', 'section']),
    starts: Schema.optional(
      Schema.Literals(['next page', 'same page', 'even page', 'odd page']).annotate({
        description: 'Where the new section starts',
      }),
    ),
  }),
  resolve: (doc, input, context) => {
    if (input.kind !== 'section' && input.starts !== undefined)
      return refuse('invalid', 'Only a section break can specify how the next section starts')
    const seat = seatAt(doc, input.where),
      making = new Making(doc, context)
    if (isRefusal(seat)) return seat
    if (
      doc.storyOf(seat.inside)?.path !== doc.main ||
      (doc.storyOf(seat.inside)?.pathTo(seat.inside) ?? []).some((e) => e.name === 'w:tbl')
    )
      return refuse('invalid', 'A break cannot stand in a table, a header, a footer or a footnote')
    if (input.kind !== 'section')
      return making.steps([
        putting(seat, [
          withId(element('w:p', {}, [runOf(input.kind === 'page' ? '\f' : '\u000E', undefined)]), making.block()),
        ]),
      ])
    if (seat.inside !== doc.body.id) return refuse('invalid', 'A section cannot begin inside a content control')
    const before = seat.after === null ? undefined : doc.find(seat.after),
      at = before === undefined || seat.after === null ? 0 : (doc.blockAt(seat.after) ?? -1) + 1,
      section = doc.sections.find((s) => at >= s.from && at < s.to) ?? sectionOf(doc, null)
    if (section === undefined) return refuse('invalid', 'This document has no section')
    const own = withoutIds(drop(section.properties, 'w:sectPrChange')),
      free = before?.name === 'w:p' && child(child(before, 'w:pPr'), 'w:sectPr') === undefined,
      closing = free
        ? instead(
            doc,
            withProperties(before, 'w:pPr', (s) => put(s, own)),
          )
        : putting(seat, [withId(element('w:p', {}, [element('w:pPr', {}, [own])]), making.block())])
    return closing === undefined
      ? refuse('invalid', 'A section cannot begin there')
      : making.steps([
          ...sectionStep(doc, making, section, (p) => following(p, kinds[input.starts ?? 'next page'])),
          closing,
        ])
  },
  example: { where: { after: 'paragraph 1' }, kind: 'page' },
})
