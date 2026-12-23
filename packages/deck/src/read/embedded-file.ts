import { refuse, type Refusal, type Role } from '@office/core'
import { anchorOf, findPlace } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
import { embeddedObject } from '../model/embedded-object.ts'
import { seesNotes, type TextEntry } from './content.ts'

export const embeddedFileOf = 'Embedded file of '
export function embeddedFile(deck: DeckReader, address: string, role: Role): TextEntry | Refusal {
  if (!seesNotes(role)) return refuse('not_allowed', 'Only editors can inspect an embedded file')
  const place = findPlace(deck, address),
    object = place?.shape === undefined ? undefined : embeddedObject(deck, place.shape.element)
  if (place === undefined || object === undefined) return refuse('invalid', 'That is not an embedded object')
  const id = anchorOf(place),
    info = {
      kind: object.file?.kind ?? 'other',
      bytes: object.bytes?.length,
      preview: object.preview,
      linked: object.linked,
    }
  return { id, place: deck.addressOf(id) ?? address, kind: 'embeddedFile', text: JSON.stringify(info) }
}
