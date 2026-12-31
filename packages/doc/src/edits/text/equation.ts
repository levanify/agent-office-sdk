import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { withChildren, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { equationsIn, equationNode, parseFormula } from '../../model/equations.ts'
import { Making } from '../../model/making.ts'
import { putAt } from '../../model/outside-revisions.ts'
import { At, paragraphAt, offsetAt, insteadOf } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const equation = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'equation',
  says: 'Insert math at an offset. Use \\frac{a}{b}, \\sqrt{x}, ^{2}, _{i}. Give a 1-based index to replace, and null to remove.',
  refuses: ['invalid', 'deleted', 'changed_since', 'not_allowed', 'unsupported'],
  input: taking({
    at: At,
    expression: Schema.NullOr(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2000))),
    index: Schema.optional(Schema.Int.check(Schema.isGreaterThan(0))),
    offset: Schema.optional(Schema.Natural),
    mathStyle: Schema.optional(Schema.Literals(['inline', 'display'])),
  }),
  resolve: (doc, { at, expression, index, offset, mathStyle }, context) => {
    const place = paragraphAt(doc, at)
    if (isRefusal(place)) return place
    if (place.spot.drawing !== undefined || place.spot.words !== undefined)
      return refuse('invalid', 'Select a paragraph for this equation')
    if (
      (index !== undefined && offset !== undefined) ||
      (expression === null && (index === undefined || mathStyle !== undefined))
    )
      return refuse(
        'invalid',
        'Use an offset to insert, an index to replace, or an index and null expression to remove',
      )
    const paragraph = place.element
    const existing = index === undefined ? undefined : equationsIn(doc, paragraph).find((item) => item.index === index)
    if (index !== undefined && !existing)
      return refuse('invalid', 'Choose a visible, editable equation on this paragraph')
    const style = mathStyle ?? existing?.mathStyle ?? 'inline'
    const formula = expression === null ? undefined : parseFormula(expression)
    if (expression !== null && !formula)
      return refuse('invalid', 'Use text, grouped scripts, fractions and square or indexed roots up to 16 levels deep')
    const nodes = formula ? [equationNode(formula, style)] : []
    const position = offsetAt(doc, place, { offset })
    if (isRefusal(position)) return position
    if (
      formula &&
      ((style === 'display' && doc.inline(paragraph).text.length !== (existing ? 1 : 0)) ||
        paragraph.children.some((c) => typeof c !== 'string' && c !== existing?.node && c.name === 'm:oMathPara'))
    )
      return refuse('invalid', 'Keep a display equation alone on its paragraph')
    const changed = existing
      ? withChildren(
          paragraph,
          paragraph.children.flatMap((c): readonly (string | Element)[] => (c === existing.node ? nodes : [c])),
        )
      : putAt(paragraph, position, nodes)
    if (nodes.some((n) => !changed.children.includes(n)))
      return refuse('unsupported', 'Insert the equation outside links or fields')
    const making = new Making(doc, context, doc.storyOf(place.id)?.path)
    return making.steps(insteadOf(doc, [changed]))
  },
  example: { at: 'paragraph 1', expression: '\\frac{x^{2}}{\\sqrt{y}}', mathStyle: 'inline' },
})
