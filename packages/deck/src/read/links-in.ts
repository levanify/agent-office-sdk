import { Address, placeFrom, type ArtifactId, type Place } from '@office/core'
import type { DeckReader } from '../model/deck.ts'

export interface LinkIn { readonly place: Place; readonly shownAt: string; readonly artifact: ArtifactId; readonly address: Address; readonly sourcePlace: Place; readonly revision: number; readonly mark: string; readonly shown: string }
export const links = (deck: DeckReader): readonly LinkIn[] => deck.margin.links.flatMap((l) => {
  const shownAt = deck.addressOf(l.at), [source = ''] = l.mark.split('|')
  return shownAt === undefined ? [] : [{ place: placeFrom(l.at), shownAt, artifact: l.artifact, address: Address.parse(l.address), sourcePlace: placeFrom(source), revision: l.revision, mark: l.mark, shown: l.shown }]
})
