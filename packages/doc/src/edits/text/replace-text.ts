import { taking, byDefault, defineEdit, isRefusal, refuse } from '@office/core'
import { foundWords } from '@office/draw'
import { elementsOf, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import { linesOfContents } from '../../model/contents-kept.ts'
import { linksReplaced } from '../../model/cited-again.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { paragraphsIn } from '../../model/flow.ts'
import { At, found, insteadOf } from '../../model/targets.ts'
import { cleanText, replacedText } from '../../model/text-changes.ts'
import { idOf } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'
import { Making } from '../../model/making.ts'

export const replaceText = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'replaceText',
  says: 'Finds words in the text, tables, headers, footers and footnotes, or in some places only, and replaces them. Their look stays',
  input: taking({
    find: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(10_000)),
    replacement: Schema.String.check(Schema.isMaxLength(100_000)),
    in: Schema.optional(
      Schema.Array(At)
        .check(Schema.isMinLength(1), Schema.isMaxLength(500))
        .annotate({ description: 'Paragraphs, tables or cells. Left out means the whole document' }),
    ),
    matchCase: byDefault(Schema.Boolean, true),
    wholeWords: byDefault(Schema.Boolean, false),
    linksMayGo: Schema.optional(Schema.Boolean),
  }),
  resolve: (doc, input, context) => {
    if (!input.replacement.isWellFormed())
      return refuse('invalid', 'Use complete Unicode characters for the replacement')
    const text = cleanText(input.replacement)
    if (text.includes('\n'))
      return refuse('invalid', 'The replacement stays in one paragraph, so it cannot hold a new line')
    const places: Element[] = [],
      seen = new Set<Element>()
    for (const address of new Set(input.in)) {
      const at = found(doc, address)
      if (isRefusal(at)) return at
      if (seen.has(at.element)) return refuse('invalid', `${address} is named twice`)
      seen.add(at.element)
      places.push(...(at.element.name === 'w:p' || at.element.name === 'w:tbl' ? [at.element] : elementsOf(at.element)))
    }
    if (input.in === undefined)
      for (const story of doc.stories)
        places.push(
          ...story.blocks.flatMap((b) => (b.name === 'w:footnote' || b.name === 'w:endnote' ? elementsOf(b) : [b])),
        )
    const next: Element[] = [],
      before: Element[] = [],
      contents = linesOfContents(doc)
    let count = 0
    for (const p of new Set(paragraphsIn(places))) {
      const id = idOf(p)
      if (id !== undefined && contents.has(id)) continue
      const words = foundWords(doc.inline(p).text, input)
      if (words.length === 0) continue
      count += words.length
      before.push(p)
      next.push(words.reduceRight((now, { from, to }) => replacedText(now, from, to, text), p))
    }
    if (count === 0)
      return refuse(
        'invalid',
        `"${input.find}" is nowhere in ${input.in === undefined ? 'this document' : 'those places'}`,
      )
    const lost = linksReplaced(doc, { before, after: next, linksMayGo: input.linksMayGo, later: context.later })
    return isRefusal(lost) ? lost : new Making(doc, context).steps([...insteadOf(doc, next), ...lost], count)
  },
  example: { find: 'second', replacement: 'third', matchCase: false, wholeWords: true },
})
