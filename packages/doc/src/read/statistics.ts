import { isRefusal, refuse, type Refusal, type Role } from '@office/core'
import { z } from 'zod'
import type { DocReader } from '../model/doc.ts'
import { paragraphsIn } from '../model/flow.ts'
import { objectCharacter } from '../model/inline.ts'
import { At, paragraphAt } from '../model/targets.ts'
import { notesIn } from './content.ts'

const Point = z.strictObject({ at: At, offset: z.int().nonnegative() })
const Scope = z.discriminatedUnion('scope', [
  z.strictObject({ scope: z.literal('selection'), from: Point, to: Point }),
  z.strictObject({ scope: z.literal('document'), includeNotes: z.boolean() }),
])
export type StatisticsScope = z.infer<typeof Scope>
interface Boundaries {
  readonly characters: { readonly segment: (text: string) => Iterable<{ readonly index: number; readonly segment: string }> }
  readonly words: { readonly segment: (text: string) => Iterable<{ readonly isWordLike?: boolean | undefined }> }
}
export interface StatisticsAsk {
  readonly what: 'statistics'
  readonly role: Role
  readonly query: StatisticsScope
  readonly boundaries: Boundaries
}
export interface Statistics { readonly characters: number; readonly withoutSpaces: number; readonly words: number }

export function statistics(doc: DocReader, { query, boundaries }: StatisticsAsk): Statistics | Refusal {
  const scope = Scope.safeParse(query)
  if (!scope.success) return refuse('invalid', 'Choose a document with or without notes, or a selection with two offsets')
  let characters = 0, withoutSpaces = 0, words = 0
  function count(text: string, from = 0, to = text.length): boolean {
    if (from > to || to > text.length) return false
    for (const { segment, index } of boundaries.characters.segment(text)) {
      const end = index + segment.length
      if (end <= from) continue
      if (index >= to) break
      if (index < from || end > to) return false
      if (segment === objectCharacter) continue
      characters++
      if (segment.trim() !== '') withoutSpaces++
    }
    for (const word of boundaries.words.segment(text.slice(from, to))) if (word.isWordLike === true) words++
    return true
  }
  const range = scope.data, paragraphs = paragraphsIn(doc.body.blocks)
  if (range.scope === 'document') {
    for (const p of paragraphs) count(doc.inline(p).text)
    if (range.includeNotes) for (const note of notesIn(doc)) for (const line of note.text.split('\n')) count(line)
    return { words, characters, withoutSpaces }
  }
  const start = paragraphAt(doc, range.from.at), end = paragraphAt(doc, range.to.at)
  if (isRefusal(start)) return start
  if (isRefusal(end)) return end
  let inside = false
  for (const p of paragraphs) {
    if (p === start.element) inside = true
    if (!inside) continue
    const text = doc.inline(p).text
    if (!count(text, p === start.element ? range.from.offset : 0, p === end.element ? range.to.offset : text.length)) return refuse('invalid', 'Use ordered offsets at character boundaries within each paragraph')
    if (p === end.element) return { words, characters, withoutSpaces }
  }
  return refuse('invalid', 'Choose two paragraphs in document body order')
}
