import { defineEdit, isRefusal, refuse } from '@office/core'
import { z } from 'zod'
import { contentsAt, contentsCode, contentsParagraphs } from '../../model/contents.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { readContentsCode } from '../../model/fields.ts'
import { Making } from '../../model/making.ts'
import { stepsBetween } from '../../model/text-steps.ts'
import { At } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

const level = z.int().min(1).max(9)
export const updateContents = defineEdit<DocReader, Doc>()({
  ...asSteps, name: 'updateContents',
  says: 'Gives a table of contents other levels, or writes all of it anew. It follows its headings by itself, so a changed heading needs no edit here',
  input: z.strictObject({ contents: At.optional().describe('Such as "contents 2". Left out if there is only one'), from: level.optional(), to: level.optional() }),
  resolve: (doc, input, context) => {
    const at = contentsAt(doc, input.contents), making = new Making(doc, context)
    if (isRefusal(at)) return at
    const { field, paragraphs } = at, now = readContentsCode(field.code), [first] = field.paragraphs, from = input.from ?? now.from, to = input.to ?? now.to
    if (first === undefined || paragraphs.length !== field.paragraphs.length) return refuse('invalid', 'We cannot find all of that table of contents')
    if (from > to && now.styles.length === 0) return refuse('invalid', 'The first level is deeper than the last')
    const before = doc.inline(paragraphs[0] ?? { name: 'w:p', attributes: {}, children: [] }).pieces[0]
    if (before !== undefined && before.field === undefined && before.text.trim() !== '') return refuse('invalid', 'Other text stands in the same paragraph as that table of contents. Split the paragraph first')
    const code = input.from === undefined && input.to === undefined ? field.code : /\\o\s+"[^"]*"/i.test(field.code) ? field.code.replace(/\\o\s+"[^"]*"/i, `\\o "${from}-${to}"`) : contentsCode(from, to)
    return making.alsoInContents(stepsBetween(doc, paragraphs, contentsParagraphs(making, { code, choice: readContentsCode(code), near: first, first, was: paragraphs })))
  },
  example: { to: 2 },
})
