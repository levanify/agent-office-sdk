import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { child, element } from '@office/ooxml'
import { Schema } from 'effect'
import { captionedAt, captionOf, nextNumber, seriesName } from '../../model/captions.ts'
import { runsFor } from '../../model/content-blocks.ts'
import { RunInput } from '../../model/content-input.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { fieldRuns } from '../../model/field-results.ts'
import { Making } from '../../model/making.ts'
import { At, putting, seatAfter, seatBefore } from '../../model/targets.ts'
import { runOf } from '../../model/text-changes.ts'
import { put, setting, withId, withProperties } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

export const addCaption = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'addCaption',
  says: 'Puts a caption such as "Figure 3: ..." beside a table, a picture or a chart. It numbers itself',
  input: taking({
    at: At,
    text: Schema.Union([
      Schema.String.check(Schema.isMaxLength(10_000)),
      Schema.Array(RunInput).check(Schema.isMinLength(1), Schema.isMaxLength(200)),
    ]),
    label: Schema.optional(
      Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(60)).annotate({
        description: 'Left out, "Table" for a table and "Figure" for the others',
      }),
    ),
    place: Schema.optional(
      Schema.Literals(['above', 'below']).annotate({ description: 'Left out, above a table and below the others' }),
    ),
  }),
  resolve: (doc, input, context) => {
    const at = captionedAt(doc, input.at),
      making = new Making(doc, context)
    if (isRefusal(at)) return at
    if (captionOf(doc, at) !== undefined)
      return refuse('invalid', 'It has a caption already. Change the text of that one')
    if (
      typeof input.text === 'string'
        ? input.text.includes('\n')
        : input.text.some((r) => 'text' in r && r.text.includes('\n'))
    )
      return refuse('invalid', 'A caption is one paragraph')
    const table = at.element.name === 'w:tbl',
      label = input.label?.trim() ?? (table ? 'Table' : 'Figure'),
      above = (input.place ?? (table ? 'above' : 'below')) === 'above',
      seat = above ? seatBefore(doc, at.id) : seatAfter(doc, at.id),
      id = making.block()
    if (isRefusal(seat)) return seat
    const words = input.text === '' ? [] : runsFor(making, input.text, undefined, id),
      series = seriesName(label),
      number = nextNumber(doc, series, doc.blockAt(at.id) ?? 0)
    if (isRefusal(words)) return words
    if (series === '') return refuse('invalid', 'The label needs a letter')
    const settings = element('w:pPr', {}, [
      setting('w:pStyle', making.standard('Caption')),
      ...(above ? [element('w:keepNext')] : []),
    ])
    if (!above && !table && child(child(at.element, 'w:pPr'), 'w:keepNext') === undefined)
      making.change(at.id, (p) => withProperties(p, 'w:pPr', (s) => put(s, element('w:keepNext'))))
    return making.steps([
      putting(seat, [
        withId(
          element('w:p', {}, [
            settings,
            runOf(`${label} `, undefined),
            ...fieldRuns(`SEQ ${series} \\* ARABIC`, String(number)),
            ...(words.length === 0 ? [] : [runOf(': ', undefined), ...words]),
          ]),
          id,
        ),
      ]),
    ])
  },
  example: { at: 'table 1', text: 'Revenue by segment' },
})
