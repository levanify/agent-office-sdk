import { Schema } from 'effect'
import { Address, isRefusal, placeFrom, type ArtifactId, type Place } from '@office/core'
import { asTheyStand, type Link } from '@office/draw'
import type { DocReader } from '../model/doc.ts'
import { orderInDocument } from '../model/file-order.ts'
import { isPageSelection } from './chosen-pages.ts'
import { nearTo } from './reach.ts'

export interface LinkIn {
  readonly id: string
  readonly shownAt: string
  readonly artifact: ArtifactId
  readonly address: Address
  readonly sourcePlace: Place
  readonly revision: number
  readonly mark: string
  readonly shown: string
}
const linkIn = (doc: DocReader, l: Link): readonly LinkIn[] => {
  const shownAt = doc.addressOf(l.at),
    [source = ''] = l.mark.split('|')
  return shownAt === undefined
    ? []
    : [
        {
          id: l.id,
          shownAt,
          artifact: l.artifact,
          address: Schema.decodeUnknownSync(Address)(l.address),
          sourcePlace: placeFrom(source),
          revision: l.revision,
          mark: l.mark,
          shown: l.shown,
        },
      ]
}
export const links = (doc: DocReader): readonly LinkIn[] => doc.margin.links.flatMap((l) => linkIn(doc, l))
export function linksShown(doc: DocReader, place: string | undefined): readonly LinkIn[] {
  const near = nearTo(doc, place !== undefined && isPageSelection(place) ? undefined : place)
  return isRefusal(near)
    ? []
    : asTheyStand(
        doc.margin.links.filter((l) => near(l.at)),
        (l) => orderInDocument(doc, l.at),
      ).flatMap((l) => linkIn(doc, l))
}
