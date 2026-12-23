import { wordFixes, type ProofLanguage, type WordFix } from '@office/draw'
import type { Element } from '@office/ooxml'
import { writeSpot } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { markOf, readBlockId, textOffset, type BlockId } from '../model/ids.ts'
import { idOf } from '../model/tree.ts'
import { proofSpans } from './proofread.ts'

export interface Suggestion extends WordFix {
  readonly at: string
  readonly block: BlockId
  readonly language: ProofLanguage
}
export function* suggestionsIn(
  doc: DocReader,
  paragraphs: Iterable<Element>,
  language: ProofLanguage,
): Generator<Suggestion> {
  for (const paragraph of paragraphs) {
    const block = readBlockId(idOf(paragraph)),
      { text } = doc.inline(paragraph)
    if (block === undefined) continue
    const was = markOf(text)
    for (const span of proofSpans(doc, paragraph, language)) {
      if (!/^en(?:-|$)/i.test(span.language)) continue
      for (const fix of wordFixes(text, span, language))
        yield {
          ...fix,
          block,
          language,
          at: writeSpot({ block, words: { from: textOffset(fix.from), to: textOffset(fix.to), was } }),
        }
    }
  }
}
