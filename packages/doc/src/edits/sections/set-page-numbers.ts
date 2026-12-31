import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { child, element, withAttributes } from '@office/ooxml'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { sectionAt, sectionStep } from '../../model/section-changes.ts'
import { At } from '../../model/targets.ts'
import { drop, put } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

const looks = { '1': 'decimal', i: 'lowerRoman', I: 'upperRoman', a: 'lowerLetter', A: 'upperLetter' } as const
export const setPageNumbers = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'setPageNumbers',
  says: 'Changes how the pages of a section are numbered, and where they start. To show the number, put { "field": "page" } into a header or footer',
  input: taking({
    section: Schema.optional(At.annotate({ description: 'Left out, every section' })),
    look: Schema.optional(Schema.Literals(['1', 'i', 'I', 'a', 'A'])),
    start: Schema.optional(
      Schema.NullOr(Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(32_767))).annotate({
        description: 'The first number. null goes on from the section before',
      }),
    ),
  }),
  resolve: (doc, input, context) => {
    const one = input.section === undefined ? undefined : sectionAt(doc, input.section),
      making = new Making(doc, context),
      { look, start } = input
    if (isRefusal(one)) return one
    if (look === undefined && start === undefined) return refuse('invalid', 'Say what should change: look or start')
    return making.steps(
      (one === undefined ? doc.sections : [one]).flatMap((s, i) =>
        sectionStep(doc, making, s, (p) => {
          const next = withAttributes(child(p, 'w:pgNumType') ?? element('w:pgNumType'), {
            ...(look === undefined ? {} : { 'w:fmt': look === '1' ? undefined : looks[look] }),
            ...(start === undefined ? {} : { 'w:start': start === null || i > 0 ? undefined : start }),
          })
          return Object.keys(next.attributes).length === 0 ? drop(p, 'w:pgNumType') : put(p, next)
        }),
      ),
    )
  },
  example: { section: 'section 1', look: 'i', start: 1 },
})
