import { elementsOf } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { paragraphsIn } from '../model/flow.ts'
import type { Found } from './doc-view.ts'

const letter = /[\p{L}\p{N}_]/u
export function foundIn(doc: DocReader, text: string, sameCase: boolean, whole: boolean): readonly Found[] {
  if (text === '') return []
  const wanted = sameCase ? text : text.toLowerCase(), out: Found[] = []
  for (const story of doc.stories) for (const p of paragraphsIn(story.blocks.flatMap((b) => (b.name === 'w:footnote' || b.name === 'w:endnote' ? elementsOf(b) : [b])))) {
    const own = doc.inline(p).text, has = sameCase ? own : own.toLowerCase(), block = p.attributes['k']
    if (block === undefined || has.length !== own.length) continue
    for (let at = has.indexOf(wanted); at >= 0; at = has.indexOf(wanted, at + wanted.length)) if (!whole || !letter.test(has.charAt(at - 1)) && !letter.test(has.charAt(at + wanted.length))) out.push({ block, from: at, to: at + wanted.length })
  }
  return out
}
