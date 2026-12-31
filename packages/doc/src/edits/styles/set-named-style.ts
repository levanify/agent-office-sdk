import { taking, byDefault, defineEdit, isRefusal, refuse } from '@office/core'
import { child, element, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { hashOf } from '../../model/ids.ts'
import { Making } from '../../model/making.ts'
import { standardStyles } from '../../model/standard-styles.data.ts'
import { ParagraphStyleInput, TextStyleInput, withParagraphStyle, withTextStyle } from '../../model/style-input.ts'
import { drop, put, setting } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

const styleName = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200))
const ordered = (style: Element, name: string, change: (e: Element) => Element): Element => {
  const now = child(style, name) ?? element(name),
    next = change(now)
  return next.children.length === 0 ? drop(style, name) : put(style, next)
}
export const setNamedStyle = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'setNamedStyle',
  says: 'Changes a named style, and with it all text that has it, or makes a new one. With numbering such as { "numbers": "1.1.1" } and a level, headings number themselves',
  input: taking({
    name: styleName,
    kind: byDefault(Schema.Literals(['paragraph', 'character']), 'paragraph'),
    basedOn: Schema.optional(Schema.NullOr(styleName)),
    next: Schema.optional(Schema.NullOr(styleName).annotate({ description: 'The style of the paragraph after it' })),
    text: Schema.optional(TextStyleInput),
    style: Schema.optional(ParagraphStyleInput),
    headingLevel: Schema.optional(
      Schema.NullOr(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(9))).annotate({
        description: 'Its level in the table of contents',
      }),
    ),
    newName: Schema.optional(styleName),
  }),
  resolve: (doc, input, context) => {
    const names = { name: input.name, basedOn: input.basedOn, next: input.next, newName: input.newName }
    const blank = Object.entries(names).flatMap(([field, value]) =>
      value?.trim() === '' ? [field + ': A style name cannot be blank'] : [],
    )
    if (blank.length > 0) return refuse('invalid', blank.join('. '))
    const { sheet } = doc.formatting,
      making = new Making(doc, context),
      there = sheet.named(input.name, input.kind),
      usual = standardStyles.some(
        (s) => s.kind === input.kind && s.name.toLowerCase() === input.name.trim().toLowerCase(),
      )
    const standard = there === undefined && usual ? making.named(input.name, input.kind) : undefined
    if (isRefusal(standard)) return standard
    if (input.kind === 'character' && (input.style !== undefined || input.headingLevel !== undefined))
      return refuse('invalid', 'A character style has no paragraph settings')
    if (input.newName !== undefined && sheet.named(input.newName, input.kind) !== undefined)
      return refuse('invalid', `There is already a style "${input.newName}"`)
    if (standard !== undefined)
      return refuse(
        'invalid',
        `"${input.name}" is not in this document yet. Use it on a paragraph first, and then change it`,
      )
    const based =
        input.basedOn === undefined || input.basedOn === null ? input.basedOn : sheet.named(input.basedOn, input.kind),
      next = input.next === undefined || input.next === null ? input.next : sheet.named(input.next, 'paragraph')
    if (typeof input.basedOn === 'string' && based === undefined)
      return refuse('invalid', `There is no style "${input.basedOn}"`)
    if (typeof input.next === 'string' && next === undefined)
      return refuse('invalid', `There is no style "${input.next}"`)
    if (
      there !== undefined &&
      based !== undefined &&
      based !== null &&
      sheet.chain(based.id).some((s) => s.id === there.id)
    )
      return refuse('invalid', `"${input.name}" would be based on itself`)
    let id = there?.id ?? `S${hashOf(input.name).toString(36)}`
    for (let n = 2; there === undefined && sheet.style(id) !== undefined; n++)
      id = `S${hashOf(input.name).toString(36)}${n}`
    const base = sheet.standard(input.kind)
    let style =
      there?.element ??
      element('w:style', { 'w:type': input.kind, 'w:customStyle': '1', 'w:styleId': id }, [
        setting('w:name', input.name.trim()),
        ...(base === undefined ? [] : [setting('w:basedOn', base.id)]),
        element('w:qFormat'),
      ])
    if (input.newName !== undefined) style = put(style, setting('w:name', input.newName.trim()))
    if (based !== undefined)
      style = based === null ? drop(style, 'w:basedOn') : put(style, setting('w:basedOn', based.id))
    if (next !== undefined) style = next === null ? drop(style, 'w:next') : put(style, setting('w:next', next.id))
    const { text, style: look, headingLevel } = input
    if (text !== undefined) style = ordered(style, 'w:rPr', (e) => withTextStyle(e, text, making.theme, 'named style'))
    if (look !== undefined) style = ordered(style, 'w:pPr', (e) => withParagraphStyle(e, look, making.theme))
    if (headingLevel !== undefined)
      style = ordered(style, 'w:pPr', (e) =>
        headingLevel === null ? drop(e, 'w:outlineLvl') : put(e, setting('w:outlineLvl', headingLevel - 1)),
      )
    const bullet = look?.bullet,
      level = (look?.level ?? headingLevel ?? 1) - 1
    if (bullet !== undefined)
      style = ordered(style, 'w:pPr', (e) =>
        bullet === null
          ? drop(e, 'w:numPr')
          : put(
              e,
              element(
                'w:numPr',
                {},
                bullet === 'none'
                  ? [setting('w:numId', 0)]
                  : [setting('w:ilvl', level), setting('w:numId', making.styleList(bullet, level, id))],
              ),
            ),
      )
    making.slot('styles', style)
    return making.steps([])
  },
  example: { name: 'Normal', kind: 'paragraph', text: { size: 11 }, style: { spaceAfter: 8 } },
})
