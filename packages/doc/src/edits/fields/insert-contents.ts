import { taking, byDefault, defineEdit, isRefusal, refuse } from '@office/core'
import { element } from '@office/ooxml'
import { Schema } from 'effect'
import { separated } from '../../model/block-steps.ts'
import { seriesName } from '../../model/captions.ts'
import { contentsCode, contentsParagraphs } from '../../model/contents.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { readContentsCode } from '../../model/fields.ts'
import { Making } from '../../model/making.ts'
import { putting, seatAt, Where } from '../../model/targets.ts'
import { runOf } from '../../model/text-changes.ts'
import { setting, withId } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

const level = Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(9))
export const insertContents = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'insertContents',
  says: 'Lists headings or captions by label, with links and page numbers',
  input: taking({
    where: Where,
    label: Schema.optional(
      Schema.String.check(
        Schema.isMinLength(1),
        Schema.isMaxLength(60),
        Schema.isPattern(/^[\p{L}\p{N}][\p{L}\p{N} _-]*$/u),
      ),
    ).annotate({ description: 'List captions in a sequence such as Figure or Table' }),
    from: byDefault(level, 1),
    to: byDefault(level, 3).annotate({ description: 'The deepest level of heading in it' }),
    title: byDefault(Schema.String.check(Schema.isMaxLength(200)), 'Contents').annotate({
      description: 'Empty for none',
    }),
  }),
  resolve: (doc, input, context) => {
    const seat = seatAt(doc, input.where),
      making = new Making(doc, context),
      code =
        input.label === undefined
          ? contentsCode(input.from, input.to)
          : 'TOC \\c "' + seriesName(input.label) + '" \\h \\z',
      first = making.block()
    if (isRefusal(seat)) return seat
    if (input.from > input.to) return refuse('invalid', 'The first level is deeper than the last')
    if (doc.storyOf(seat.inside)?.path !== doc.main)
      return refuse('invalid', 'A table of contents stands in the text of the document')
    const title =
      input.title.trim() === ''
        ? []
        : [
            withId(
              element('w:p', {}, [
                element('w:pPr', {}, [setting('w:pStyle', making.standard('TOCHeading'))]),
                runOf(input.title.trim(), undefined),
              ]),
              making.block(),
            ),
          ]
    const control = withId(
      element('w:sdt', {}, [
        element('w:sdtPr', {}, [
          setting('w:id', making.number()),
          element('w:docPartObj', {}, [setting('w:docPartGallery', 'Table of Contents'), element('w:docPartUnique')]),
        ]),
        withId(
          element('w:sdtContent', {}, [
            ...title,
            ...contentsParagraphs(making, { code, choice: readContentsCode(code), near: seat.after, first }),
          ]),
          making.block(),
        ),
      ]),
      making.block(),
    )
    return making.steps([putting(seat, separated(doc, seat, [control], making.block))])
  },
  example: { where: 'start', from: 1, to: 3, title: 'Contents' },
})
