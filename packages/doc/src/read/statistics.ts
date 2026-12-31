import { oneBy, taking, readAs, isRefusal, refuse, type Refusal, type Role } from '@office/core'
import { elementsOf } from '@office/ooxml'
import { Result, Schema } from 'effect'
import type { DocReader } from '../model/doc.ts'
import { paragraphsIn } from '../model/flow.ts'
import { objectCharacter } from '../model/inline.ts'
import { At, found, paragraphAt, stretchOf } from '../model/targets.ts'
import { notesIn } from './content.ts'
import { reachOf } from './reach.ts'

const Point = taking({ at: At, offset: Schema.Natural })
const Scope = oneBy('scope', [
  taking({ scope: Schema.Literal('selection'), from: Point, to: Point }),
  taking({ scope: Schema.Literal('document'), includeNotes: Schema.Boolean }),
  taking({ scope: Schema.Literal('place'), at: At }),
])
export type StatisticsScope = typeof Scope.Type
export interface Boundaries {
  readonly characters: {
    readonly segment: (text: string) => Iterable<{ readonly index: number; readonly segment: string }>
  }
  readonly words: { readonly segment: (text: string) => Iterable<{ readonly isWordLike?: boolean | undefined }> }
}
interface Counting {
  readonly query: StatisticsScope
  readonly boundaries: Boundaries
}
export interface StatisticsAsk extends Counting {
  readonly what: 'statistics'
  readonly role: Role
}
export interface Statistics {
  readonly characters: number
  readonly withoutSpaces: number
  readonly words: number
}

export function statistics(doc: DocReader, { query, boundaries }: Counting): Statistics | Refusal {
  const scope = readAs(Scope, query)
  if (Result.isFailure(scope))
    return refuse('invalid', 'Choose a document with or without notes, or a selection with two offsets')
  let characters = 0,
    withoutSpaces = 0,
    words = 0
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
  const range = scope.success,
    paragraphs = paragraphsIn(doc.body.blocks)
  if (range.scope === 'document') {
    for (const p of paragraphs) count(doc.inline(p).text)
    if (range.includeNotes) for (const note of notesIn(doc)) for (const line of note.text.split('\n')) count(line)
    return { words, characters, withoutSpaces }
  }
  if (range.scope === 'place') {
    const at = found(doc, range.at),
      reach = reachOf(doc, range.at)
    if (isRefusal(at)) return at
    if (isRefusal(reach)) return reach
    if (at.spot.words !== undefined) {
      const { text } = doc.inline(at.element),
        part = stretchOf(text, at.spot.words)
      if (isRefusal(part)) return part
      if (!count(text, part.from, part.to)) return refuse('invalid', 'Choose whole characters')
      return { words, characters, withoutSpaces }
    }
    const elements = reach.kind === 'blocks' ? reach.blocks.map((b) => b.element) : [reach.element]
    for (const e of elements)
      for (const p of paragraphsIn(e.name === 'w:p' || e.name === 'w:tbl' ? [e] : elementsOf(e)))
        count(doc.inline(p).text)
    return { words, characters, withoutSpaces }
  }
  const start = paragraphAt(doc, range.from.at),
    end = paragraphAt(doc, range.to.at)
  if (isRefusal(start)) return start
  if (isRefusal(end)) return end
  let inside = false
  for (const p of paragraphs) {
    if (p === start.element) inside = true
    if (!inside) continue
    const text = doc.inline(p).text
    if (!count(text, p === start.element ? range.from.offset : 0, p === end.element ? range.to.offset : text.length))
      return refuse('invalid', 'Use ordered offsets at character boundaries within each paragraph')
    if (p === end.element) return { words, characters, withoutSpaces }
  }
  return refuse('invalid', 'Choose two paragraphs in document body order')
}
