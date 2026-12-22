import { defineEdit, isRefusal, refuse } from '@office/core'
import { mapElements, withAttributes, withChildren, type Element } from '@office/ooxml'
import { z } from 'zod'
import { contentsParagraphs } from '../../model/contents.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { fieldRuns, withResults } from '../../model/field-results.ts'
import { readContentsCode } from '../../model/fields.ts'
import { Making } from '../../model/making.ts'
import type { Step } from '../../model/steps.ts'
import { At, paragraphAt } from '../../model/targets.ts'
import { stepsBetween } from '../../model/text-steps.ts'
import { idOf } from '../../model/tree.ts'
import { clockAnswer, datePictures, instructions } from '../../model/word-expressions.ts'
import { fieldsFor } from '../../model/word-fields.ts'
import { asSteps } from '../undo/put-back.ts'

export const updateWordFields = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'updateWordFields',
  says: 'Refresh selected body fields. Use at for one paragraph and requireAll to stop on unsupported or locked fields. Use insertDate with at alone to append a date.',
  input: z.strictObject({
    at: At.optional(),
    instructions: z.array(z.enum(instructions)).min(1).max(instructions.length).optional(),
    updatePolicy: z.enum(['supported', 'requireAll']).optional(),
    insertDate: z.enum(datePictures).optional(),
  }),
  example: { at: 'paragraph 1', insertDate: 'yyyy-MM-dd' },
  resolve: (doc, { at, instructions, updatePolicy, insertDate }, context) => {
    const target = at === undefined ? undefined : paragraphAt(doc, at)
    if (isRefusal(target)) return target
    if (target !== undefined && doc.storyOf(target.id)?.path !== doc.main)
      return refuse('invalid', 'Choose a paragraph in the document body')
    const making = new Making(doc, context)
    if (insertDate !== undefined) {
      if (target === undefined || instructions !== undefined || updatePolicy !== undefined)
        return refuse('invalid', 'Choose a paragraph and insert a date separately from refreshing fields')
      const code = 'DATE \\@ "' + insertDate + '"',
        shown = clockAnswer(code, context.now)
      if (shown === undefined) return refuse('invalid', 'The time of this edit must be in UTC')
      making.change(target.id, (p) => withChildren(p, [...p.children, ...fieldRuns(code, shown)]))
      return making.steps([])
    }
    const rows = fieldsFor(doc, context.now),
      chosen = instructions === undefined ? undefined : new Set<string>(instructions)
    const lists: Step[] = []
    let count = 0
    for (const p of target === undefined ? doc.paragraphs : [target.element]) {
      const id = idOf(p)
      if (id === undefined) continue
      const values = new Map<Element, string>(),
        pages = new Set<Element>()
      for (const row of rows(p)) {
        if (chosen !== undefined && !chosen.has(row.name)) continue
        if (row.info.state === 'locked' || row.info.state === 'unsupported') {
          if (updatePolicy === 'requireAll')
            return refuse(
              'invalid',
              'A selected field is locked or unsupported. Inspect the fields or refresh only supported fields.',
            )
          continue
        }
        if (row.contents !== undefined) {
          const { code, paragraphs } = row.contents
          if (target !== undefined && paragraphs.length > 1)
            return refuse('invalid', 'Choose the body to update a table of contents that spans paragraphs')
          const next = contentsParagraphs(making, {
            code,
            choice: readContentsCode(code),
            near: id,
            first: id,
            was: paragraphs,
          })
          lists.push(...stepsBetween(doc, paragraphs, next))
        }
        if (row.page !== undefined) pages.add(row.page)
        for (const [start, answer] of row.values) values.set(start, answer)
        count++
      }
      if (pages.size > 0 || values.size > 0)
        making.change(id, (current) => {
          const dirty =
            pages.size === 0
              ? current
              : mapElements(current, (e) => (pages.has(e) ? withAttributes(e, { 'w:dirty': 'true' }) : e))
          return withResults(dirty, values)
        })
    }
    if (count === 0) return refuse('invalid', 'No supported, unlocked fields match this selection')
    return lists.length === 0 ? making.steps([], count) : making.alsoInContents(lists, count)
  },
})
