import type { ArtifactId } from '@office/core'
import type { Element } from '@office/ooxml'
import type { DeckReader } from './deck.ts'
import { isEmbedded } from './parts.ts'
import { referencesIn } from './relations.ts'

export function embeddedIn(deck: DeckReader, shapes: readonly Element[]): readonly (ArtifactId | undefined)[] {
  const seen = new Set<string>(), waiting = shapes.flatMap((e) => referencesIn(e)).filter((r) => !r.external).map((r) => r.target), found: (ArtifactId | undefined)[] = []
  for (let path = waiting.pop(); path !== undefined; path = waiting.pop()) {
    const part = seen.has(path) ? undefined : deck.part(path), tree = part === undefined || !part.type.endsWith('xml') ? undefined : deck.tree(path)
    seen.add(path)
    if (part !== undefined && isEmbedded(part)) found.push(part.from)
    if (tree !== undefined) waiting.push(...referencesIn(tree).filter((r) => !r.external).map((r) => r.target))
  }
  return found
}
