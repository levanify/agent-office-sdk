import { Address, placeFrom, type ArtifactId, type Place } from '@office/core'
import type { DocReader } from '../model/doc.ts'

export interface LinkIn { readonly id: string; readonly shownAt: string; readonly artifact: ArtifactId; readonly address: Address; readonly sourcePlace: Place; readonly revision: number; readonly mark: string; readonly shown: string }
export const links = (doc: DocReader): readonly LinkIn[] => doc.margin.links.flatMap((l) => {
  const shownAt = doc.addressOf(l.at), [source = ''] = l.mark.split('|')
  return shownAt === undefined ? [] : [{ id: l.id, shownAt, artifact: l.artifact, address: Address.parse(l.address), sourcePlace: placeFrom(source), revision: l.revision, mark: l.mark, shown: l.shown }]
})
