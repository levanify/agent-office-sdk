import { Schema } from 'effect'
import { Amount, ArtifactId, UserText, record } from '@office/core'
import { SlideId } from './ids.ts'
import { spotBetween } from './spot-between.ts'

export const SlideEntry = record({
  id: SlideId,
  path: UserText,
  number: Schema.optional(Amount),
  section: Schema.optional(UserText),
  notesFrom: Schema.optional(ArtifactId),
})
export type SlideEntry = typeof SlideEntry.Type
export const Section = record({ id: UserText, name: UserText, collapsed: Schema.optional(Schema.Literal(true)) })
export type Section = typeof Section.Type

export interface SlideSeat {
  readonly after: SlideId | 'start' | 'end'
  readonly before?: SlideId | 'end' | undefined
}
export function slideBetween(
  slides: readonly SlideEntry[],
  { after, before }: SlideSeat,
  next: SlideEntry,
): readonly SlideEntry[] {
  const spot =
    after === 'end'
      ? slides.length
      : (spotBetween(
          slides.map((s) => s.id),
          after === 'start' ? undefined : after,
          before,
          next.id,
        ) ?? slides.length)
  return [...slides.slice(0, spot), next, ...slides.slice(spot)]
}
