import { Schema } from 'effect'
import { UserText, refuse, type Context, type Refusal } from '@office/core'
import { bytesOfText } from '@office/ooxml'
import type { DeckChange } from './changes.ts'
import type { DeckReader } from './deck.ts'
import { contentMark } from './encoding.ts'
import type { SlideId } from './ids.ts'
import type { SlideEntry } from './slides.ts'
import { fieldIdOf } from './link-fields.ts'

export const guid = (context: Pick<Context, 'ids'>): string =>
  fieldIdOf(`t_${contentMark(bytesOfText(context.ids.next()))}`)
export function sectionAfter(deck: DeckReader, after: SlideId | 'start' | 'end'): UserText | undefined {
  return after === 'start'
    ? (deck.slides[0]?.section ?? deck.sections[0]?.id)
    : after === 'end'
      ? (deck.slides.at(-1)?.section ?? deck.sections.at(-1)?.id)
      : deck.slide(after)?.section
}
export function sectionChanges(
  deck: DeckReader,
  slide: SlideEntry,
  name: string | null,
  context: Pick<Context, 'ids'>,
): readonly DeckChange[] | Refusal<'invalid'> {
  const index = deck.slides.findIndex((s) => s.id === slide.id),
    own = deck.sections.find((s) => s.id === slide.section),
    begins = own !== undefined && deck.slides[index - 1]?.section !== own.id
  const tail = deck.slides.slice(index).filter((s) => s.section === slide.section)
  if (name === null) {
    if (!begins) return refuse('invalid', 'No section begins at that slide')
    const before = deck.sections[deck.sections.indexOf(own) - 1]
    if (before === undefined && deck.sections.length > 1)
      return refuse('invalid', 'The first section can only go when it is the last one left')
    return [
      {
        kind: 'setSections',
        sections: deck.sections.filter((s) => s !== own),
        slides: tail.map((s) => ({ slide: s.id, section: before?.id })),
      },
    ]
  }
  const text = name.trim()
  if (text === '') return refuse('invalid', 'A section needs a name')
  if (begins)
    return [
      {
        kind: 'setSections',
        sections: deck.sections.map((s) => (s === own ? { ...s, name: Schema.decodeUnknownSync(UserText)(text) } : s)),
        slides: [],
      },
    ]
  const next = {
      id: Schema.decodeUnknownSync(UserText)(guid(context)),
      name: Schema.decodeUnknownSync(UserText)(text),
    },
    moved = tail.map((s) => ({ slide: s.id, section: next.id }))
  if (own !== undefined)
    return [
      { kind: 'setSections', sections: deck.sections.flatMap((s) => (s === own ? [s, next] : [s])), slides: moved },
    ]
  const first = {
      id: Schema.decodeUnknownSync(UserText)(guid(context)),
      name: Schema.decodeUnknownSync(UserText)('Default Section'),
    },
    earlier = deck.slides.slice(0, index).map((s) => ({ slide: s.id, section: first.id }))
  return [
    {
      kind: 'setSections',
      sections: earlier.length === 0 ? [next, ...deck.sections] : [first, next, ...deck.sections],
      slides: [...earlier, ...moved],
    },
  ]
}
