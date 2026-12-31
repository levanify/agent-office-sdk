import { Watermark } from '../../model/watermark.ts'
import { markHeaders } from '../../model/marked-header.ts'
import { taking, byDefault, defineEdit, isRefusal, refuse } from '@office/core'
import { child, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import { BlockInput } from '../../model/content-input.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import type { Section } from '../../model/flow.ts'
import { Making } from '../../model/making.ts'
import { pageShape } from '../../model/measures.ts'
import { newEdge } from '../../model/new-edge.ts'
import {
  edgeKinds,
  edgeRelation,
  evenPages,
  hasEdge,
  sectionAt,
  sectionStep,
  withEdge,
  type EdgePages,
} from '../../model/section-changes.ts'
import { At } from '../../model/targets.ts'
import { put, setting, switchOf, valueOf, wholeOf } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

export const setHeaderFooter = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'setHeaderFooter',
  says: 'Writes the header or the footer of a section, for all its pages, for the first one, or for the even ones. Use { "field": "page" } for the number of the page. A tab moves on to the middle and then to the right',
  input: taking({
    section: byDefault(Schema.Union([Schema.Literal('all'), At]), 'all').annotate({
      description: '"all", "section 2" or a place in it',
    }),
    kind: Schema.Literals(['header', 'footer']),
    pages: byDefault(Schema.Literals(['all', 'first', 'even', 'others']), 'all').annotate({
      description: '"others" are those that have none of their own',
    }),
    content: Schema.NullOr(
      Schema.Union([
        Schema.Array(BlockInput).check(Schema.isMinLength(1), Schema.isMaxLength(100)),
        Watermark,
        Schema.Literal('previous'),
      ]),
    ).annotate({
      description:
        'null clears content, "previous" follows the section before. On all pages of a header, {watermark} changes just its background mark, null removes it',
    }),
  }),
  resolve: (doc, input, context) => {
    const one = input.section === 'all' ? undefined : sectionAt(doc, input.section),
      making = new Making(doc, context),
      { kind, pages } = input,
      content = input.content ?? [{ paragraph: '' }]
    if (isRefusal(one)) return one
    if (content === 'previous' && (one === undefined || one.number === 1))
      return refuse('invalid', 'Choose a section that has one before it')
    if (content !== 'previous' && 'watermark' in content)
      return kind === 'header' && pages === 'all'
        ? markHeaders(making, one, content.watermark)
        : refuse('invalid', 'Apply a watermark to all header pages of the section')
    const next = new Map(doc.sections.map((s) => [s.id, s.properties])),
      change = (s: Section, to: (p: Element) => Element): void => {
        next.set(s.id, to(next.get(s.id) ?? s.properties))
      },
      even = evenPages(doc)
    const types = (s: Section): readonly EdgePages[] =>
      pages === 'first'
        ? ['first']
        : pages === 'even'
          ? ['even']
          : pages === 'others'
            ? ['default']
            : [
                'default',
                ...(switchOf(s.properties, 'w:titlePg') === true ? ['first' as const] : []),
                ...(even ? ['even' as const] : []),
              ]
    const after = one === undefined ? undefined : doc.sections[one.number]
    if (one !== undefined && after !== undefined)
      for (const type of types(after))
        if (!hasEdge(after.properties, kind, type)) {
          const before =
            edgeRelation(doc, one, kind, type) ??
            newEdge(making, kind, [{ paragraph: '' }], pageShape(after.properties))
          if (isRefusal(before)) return before
          change(after, (p) => withEdge(p, kind, type, before))
        }
    for (const s of doc.sections) {
      if (content === 'previous') continue
      if (pages === 'first' && (one === undefined || one === s) && switchOf(s.properties, 'w:titlePg') !== true) {
        const start = wholeOf(child(s.properties, 'w:pgNumType')?.attributes['w:start']),
          mode = valueOf(s.properties, 'w:type')
        const opening =
          even &&
          (s.number > 1 && (mode === 'evenPage' || mode === 'oddPage')
            ? mode === 'evenPage'
            : start !== undefined && start % 2 === 0)
            ? 'even'
            : 'default'
        for (const k of edgeKinds)
          if (!hasEdge(s.properties, k, 'first')) {
            const usual = edgeRelation(doc, s, k, opening)
            if (usual !== undefined) change(s, (p) => withEdge(p, k, 'first', usual))
          }
        change(s, (p) => put(p, setting('w:titlePg', true)))
      }
      if (pages === 'even' && !even)
        for (const k of edgeKinds) {
          const usual = edgeRelation(doc, s, k, 'default')
          if (usual !== undefined) change(s, (p) => withEdge(p, k, 'even', usual))
        }
    }
    if (content !== 'previous' && pages === 'even' && !even)
      making.slot('settings', setting('w:evenAndOddHeaders', true))
    let written: { readonly width: number; readonly relation: string } | undefined
    for (const s of one === undefined ? doc.sections : [one]) {
      const shape = pageShape(s.properties),
        width = shape.width - shape.left - shape.right,
        same = written !== undefined && Math.abs(written.width - width) < 0.5 ? written : undefined,
        relation = content === 'previous' ? undefined : (same?.relation ?? newEdge(making, kind, content, shape))
      if (isRefusal(relation)) return relation
      if (relation !== undefined) written = { width, relation }
      for (const type of types(s)) change(s, (p) => withEdge(p, kind, type, relation))
    }
    return making.steps(
      doc.sections.flatMap((s) => {
        const now = next.get(s.id)
        return now === undefined || now === s.properties ? [] : sectionStep(doc, making, s, () => now)
      }),
    )
  },
  example: {
    section: 'all',
    kind: 'footer',
    pages: 'all',
    content: [{ paragraph: [{ text: 'Confidential\t\tPage ' }, { field: 'page' }] }],
  },
})
