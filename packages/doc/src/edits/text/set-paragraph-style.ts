import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { child, element, elementsOf, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import { paragraphSettings } from '../../model/content-blocks.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { paragraphsIn } from '../../model/flow.ts'
import { Making } from '../../model/making.ts'
import { ParagraphStyleInput } from '../../model/style-input.ts'
import { At, found, insteadOf } from '../../model/targets.ts'
import { idOf, setOrDrop, withProperties } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

export const setParagraphStyle = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'setParagraphStyle',
  says: 'Changes the alignment, spacing, indents, bullets, level, named style and page rules of paragraphs. A table, a cell or a footnote means every paragraph in it',
  input: taking({
    at: Schema.Union([At, Schema.Array(At).check(Schema.isMinLength(1), Schema.isMaxLength(5_000))]),
    named: Schema.optional(
      Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200)).annotate({
        description: 'Such as "Heading 1". What was set by hand on the paragraph stays, unless "clear" is true',
      }),
    ),
    clear: Schema.optional(Schema.Boolean),
    style: Schema.optional(
      taking({
        ...ParagraphStyleInput.fields,
        suppressLineNumbers: Schema.optional(
          Schema.NullOr(Schema.Boolean).annotate({
            description: 'Exclude these paragraphs from the section line count. Use null to inherit the style.',
          }),
        ),
      }),
    ),
  }),
  resolve: (doc, input, context) => {
    const making = new Making(doc, context),
      all = new Map<string, Element>(),
      seen = new Set<Element>()
    for (const address of typeof input.at === 'string' ? [input.at] : input.at) {
      const at = found(doc, address)
      if (isRefusal(at)) return at
      if (seen.has(at.element)) return refuse('invalid', `${address} is named twice`)
      seen.add(at.element)
      for (const p of at.element.name === 'w:p' || at.element.name === 'w:tbl'
        ? paragraphsIn([at.element])
        : paragraphsIn(elementsOf(at.element)))
        all.set(idOf(p) ?? '', p)
    }
    const next: Element[] = []
    for (const p of all.values()) {
      const before = child(p, 'w:pPr'),
        mark = child(before, 'w:rPr'),
        section = child(before, 'w:sectPr'),
        style = child(before, 'w:pStyle')
      const start =
          input.clear === true
            ? element('w:pPr', {}, [input.named === undefined ? style : undefined, mark, section])
            : (before ?? element('w:pPr')),
        settings = paragraphSettings(making, start, input.named, input.style)
      if (isRefusal(settings)) return settings
      next.push(
        withProperties(p, 'w:pPr', () =>
          setOrDrop(settings, 'w:suppressLineNumbers', input.style?.suppressLineNumbers),
        ),
      )
    }
    return making.steps(insteadOf(doc, next))
  },
  example: { at: 'paragraph 1', named: 'Heading 1', style: { spaceAfter: 6, keepWithNext: true } },
})
