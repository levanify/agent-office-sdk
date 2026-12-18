import { z } from 'zod'
import { Amount, ArtifactId, UserText, record } from '@office/core'
import { SlideId } from './ids.ts'

export const SlideEntry = record({ id: SlideId, path: UserText, number: Amount.optional(), section: UserText.optional(), notesFrom: ArtifactId.optional() })
export type SlideEntry = z.infer<typeof SlideEntry>
export const Section = record({ id: UserText, name: UserText })
export type Section = z.infer<typeof Section>

export function slideAfter(slides: readonly SlideEntry[], after: SlideId | 'start' | 'end', next: SlideEntry): readonly SlideEntry[] {
  const at = after === 'start' ? -1 : slides.findIndex((s) => s.id === after)
  const spot = after === 'end' || (at < 0 && after !== 'start') ? slides.length : at + 1
  return [...slides.slice(0, spot), next, ...slides.slice(spot)]
}
