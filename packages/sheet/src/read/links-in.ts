import { Address, placeFrom, type ArtifactId, type Place, ownData } from '@office/core'
import type { WorkbookReader } from '../model/workbook.ts'
const readAddress = ownData(Address)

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
export const linksIn = (book: WorkbookReader): readonly LinkIn[] =>
  book.margin.links.flatMap((l) => {
    const shownAt = book.addressOf(l.at),
      [source = ''] = l.mark.split('|')
    return shownAt === undefined
      ? []
      : [
          {
            id: l.id,
            shownAt,
            artifact: l.artifact,
            address: readAddress(l.address),
            sourcePlace: placeFrom(source),
            revision: l.revision,
            mark: l.mark,
            shown: l.shown,
          },
        ]
  })
