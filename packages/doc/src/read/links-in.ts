import { Address, placeFrom, type ArtifactId, type Place } from '@office/core'
import { readSpot } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { linkPlace } from '../model/places.ts'

export interface LinkIn { readonly place: Place; readonly shownAt: string; readonly artifact: ArtifactId; readonly address: Address; readonly sourcePlace: Place; readonly revision: number; readonly mark: string; readonly shown: string }
export const links = (doc: DocReader): readonly LinkIn[] => doc.margin.links.flatMap((l) => {
  const spot = readSpot(l.at), shownAt = doc.addressOf(l.at), [source = ''] = l.mark.split('|')
  return spot === undefined || shownAt === undefined ? [] : [{ place: linkPlace(doc, spot.block, l.id), shownAt, artifact: l.artifact, address: Address.parse(l.address), sourcePlace: placeFrom(source), revision: l.revision, mark: l.mark, shown: l.shown }]
})
