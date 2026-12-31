import { Schema } from 'effect'
import { Address, isRefusal, placeFrom, type ArtifactId, type Place } from '@office/core'
import { asTheyStand, linkedWords, type Link } from '@office/draw'
import type { DeckReader } from '../model/deck.ts'
import { orderInDeck } from '../model/file-order.ts'
import { nearTo } from './places.ts'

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
const linkIn = (deck: DeckReader, l: Link, shown: string): readonly LinkIn[] => {
  const shownAt = deck.addressOf(l.at),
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
          shown,
        },
      ]
}
export const links = (deck: DeckReader): readonly LinkIn[] => deck.margin.links.flatMap((l) => linkIn(deck, l, l.shown))
export const linkShown = (deck: DeckReader, link: Link): string =>
  link.feeds === undefined ? link.shown : linkedWords(deck.charts.files(link.at), link)
export function linksShown(deck: DeckReader, place: string | undefined): readonly LinkIn[] {
  const near = nearTo(deck, place)
  return isRefusal(near)
    ? []
    : asTheyStand(
        deck.margin.links.filter((l) => near(l.at)),
        (l) => orderInDeck(deck, l.at),
      ).flatMap((l) => linkIn(deck, l, linkShown(deck, l)))
}
