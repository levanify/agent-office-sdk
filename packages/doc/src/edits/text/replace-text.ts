import { defineEdit, isRefusal, refuse } from '@office/core'
import { elementsOf, type Element } from '@office/ooxml'
import { z } from 'zod'
import type { Doc, DocReader } from '../../model/doc.ts'
import { paragraphsIn } from '../../model/flow.ts'
import { At, found, insteadOf, keepsLinks, lostLinks } from '../../model/targets.ts'
import { cleanText, replacedText } from '../../model/text-changes.ts'
import { asSteps } from '../undo/put-back.ts'
import { Making } from '../../model/making.ts'

const letter = /[\p{L}\p{N}_]/u
export const replaceText = defineEdit<DocReader, Doc>()({
  ...asSteps, name: 'replaceText',
  says: 'Finds words in the text, tables, headers, footers and footnotes, or in some places only, and replaces them. Their look stays',
  input: z.strictObject({ find: z.string().min(1).max(10_000), replacement: z.string().max(100_000), in: z.array(At).min(1).max(500).optional().describe('Paragraphs, tables or cells. Left out means the whole document'), matchCase: z.boolean().default(true), wholeWords: z.boolean().default(false), linksMayGo: z.boolean().optional() }),
  resolve: (doc, input, context) => {
    if (input.replacement.includes('\n')) return refuse('invalid', 'The replacement stays in one paragraph, so it cannot hold a new line')
    const places: Element[] = []
    for (const address of input.in ?? []) { const at = found(doc, address); if (isRefusal(at)) return at; places.push(...(at.element.name === 'w:p' || at.element.name === 'w:tbl' ? [at.element] : elementsOf(at.element))) }
    if (input.in === undefined) for (const story of doc.stories) places.push(...story.blocks.flatMap((b) => (b.name === 'w:footnote' || b.name === 'w:endnote' ? elementsOf(b) : [b])))
    const wanted = input.matchCase ? input.find : input.find.toLowerCase(), next: Element[] = [], before: Element[] = [], text = cleanText(input.replacement)
    let count = 0
    for (const p of new Set(paragraphsIn(places))) {
      const has = input.matchCase ? doc.inline(p).text : doc.inline(p).text.toLowerCase(), starts: number[] = []
      if (has.length !== doc.inline(p).text.length) continue
      for (let at = has.indexOf(wanted); at >= 0; at = has.indexOf(wanted, at + wanted.length)) if (!input.wholeWords || (!letter.test(has.charAt(at - 1)) && !letter.test(has.charAt(at + wanted.length)))) starts.push(at)
      if (starts.length === 0) continue
      count += starts.length
      before.push(p)
      next.push(starts.reduceRight((now, at) => replacedText(now, at, at + wanted.length, text), p))
    }
    if (count === 0) return refuse('invalid', `"${input.find}" is nowhere in ${input.in === undefined ? 'this document' : 'those places'}`)
    const lost = lostLinks(doc, before, next)
    return keepsLinks(lost, input.linksMayGo) ?? new Making(doc, context).steps([...insteadOf(doc, next), ...lost], count)
  },
  example: { find: 'second', replacement: 'third', matchCase: false, wholeWords: true },
})
